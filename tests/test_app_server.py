"""app_server：文件清单过滤、结果映射、路径安全、凭据内存存储。"""
import io
import json
import os
import threading
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

import pytest

import app_server
from app_server import (UploadJob, _CREDS, _job_meta, build_result, get_job,
                        is_processable, list_workbooks, run_daily,
                        safe_workbook_path)


# ---------- 文件过滤与清单 ----------

def test_is_processable_rules():
    assert is_processable("收卡记录表-9.10.xlsx")
    assert not is_processable("收卡记录表-9.10-已同步.xlsx")
    assert not is_processable("收卡记录表-已完成.xlsx")
    assert not is_processable("收卡记录表_本地测试副本.xlsx")
    assert not is_processable("~$收卡记录表-9.10.xlsx")
    assert not is_processable(".~收卡记录表-9.10.xlsx")
    assert not is_processable("说明.docx")


def test_list_workbooks_filters_and_infers_date(tmp_path):
    (tmp_path / "收卡记录表-9.10.xlsx").write_bytes(b"a")
    (tmp_path / "收卡记录表-9.10-已同步.xlsx").write_bytes(b"b")
    (tmp_path / "收卡记录表-已完成.xlsx").write_bytes(b"c")
    files = list_workbooks(tmp_path)
    assert [f["name"] for f in files] == ["收卡记录表-9.10.xlsx"]
    assert files[0]["businessDate"] == "2026-09-09"


def test_safe_workbook_path_blocks_traversal(tmp_path):
    target = tmp_path / "收卡记录表-9.10.xlsx"
    target.write_bytes(b"x")
    assert safe_workbook_path("收卡记录表-9.10.xlsx", tmp_path) == target.resolve()
    for bad in ("../.env", "backups/x.xlsx", "收卡记录表-9.10-已同步.xlsx", "不存在.xlsx", ""):
        with pytest.raises(ValueError):
            safe_workbook_path(bad, tmp_path)


def test_job_meta_recovers_generated_output_from_disk(tmp_path):
    source = tmp_path / "收卡记录表-9.13.xlsx"
    output = tmp_path / "收卡记录表-9.13-已同步.xlsx"
    source.write_bytes(b"source")
    output.write_bytes(b"output")
    job = UploadJob(
        job_id="job-recovery-test",
        directory=tmp_path,
        original_name=source.name,
        input_name=source.name,
        created_at=0,
    )

    meta = _job_meta(job)

    assert meta["state"] == "generated"
    assert meta["outputName"] == output.name
    assert meta["downloadUrl"] == "/api/download/job-recovery-test"


def test_get_job_recovers_persisted_job_after_server_restart(tmp_path, monkeypatch):
    job_id = "PersistedJobId1234"
    directory = tmp_path / f"job-{job_id}-randomsuffix"
    directory.mkdir()
    (directory / "收卡记录表-9.13.xlsx").write_bytes(b"source")
    (directory / "收卡记录表-9.13-已同步.xlsx").write_bytes(b"output")
    monkeypatch.setattr(app_server, "jobs_root", lambda: tmp_path)
    app_server._JOBS.clear()

    job = get_job(job_id)

    assert job.job_id == job_id
    assert job.input_name == "收卡记录表-9.13.xlsx"
    assert job.output_name == "收卡记录表-9.13-已同步.xlsx"


# ---------- 结果映射 ----------

def _res(code, summary=None, stderr=""):
    return {"exit_code": code, "stdout": "", "stderr": stderr,
            "summary": summary, "report_md": None}


def test_build_result_login_failed():
    out = build_result(_res(3, stderr="[阻塞] 环境变量未设置"), write=False)
    assert out["kind"] == "site-unavailable"
    assert "环境变量未设置" in out["message"]
    assert out["summary"] is None


def test_build_result_batch_mismatch():
    out = build_result(_res(5, {"date": "2026-09-08", "source_records_raw": 68,
                                "matched_rows": 63, "cells_written_by_column": {"G": 63},
                                "critical_anomaly_count": 0, "anomaly_counts": {},
                                "source_meta": {"batch_check": "MISMATCH: x"}}), write=True)
    assert out["kind"] == "batch-mismatch"
    assert out["summary"]["batchCheck"].startswith("MISMATCH")


def test_build_result_blocked_with_apply_error():
    out = build_result(_res(4, {"apply_error": "存在关键异常 13 条", "anomaly_counts": {},
                                "cells_written_by_column": {}, "critical_anomaly_count": 13}),
                       write=True)
    assert out["kind"] == "blocked"
    assert "关键异常" in out["message"]


def test_build_result_ok_metrics():
    out = build_result(_res(0, {"date": "2026-09-09", "source_records_raw": 68,
                                "matched_rows": 68, "rows_written": 68,
                                "cells_written_by_column": {"G": 68, "H": 68, "I": 7},
                                "critical_anomaly_count": 0,
                                "anomaly_counts": {"same_rate_keep_old_i": 52},
                                "source_meta": {"batch_check": "OK: 匹配"},
                                "output_path": "/x/收卡记录表-9.10-已同步.xlsx",
                                "final_result": "written"}), write=True)
    s = out["summary"]
    assert out["kind"] == "ok"
    assert (s["sourceRecords"], s["matchedRows"]) == (68, 68)
    assert (s["cellsG"], s["cellsH"], s["cellsI"]) == (68, 68, 7)
    assert s["outputPath"].endswith("-已同步.xlsx")


# ---------- HTTP 层 ----------

@pytest.fixture()
def server(tmp_path, monkeypatch):
    """真实 HTTP 服务器 + 假的 run_daily，不打真实网站。"""
    import http.server
    fake_files = [{"name": "收卡记录表-9.10.xlsx", "size": 1, "mtime": "2026-09-10 09:00",
                   "businessDate": "2026-09-09"}]
    monkeypatch.setattr(app_server, "list_workbooks", lambda root=None: fake_files)
    monkeypatch.setattr(app_server, "jobs_root", lambda: tmp_path / "jobs")
    app_server._JOBS.clear()
    calls = []

    def fake_run(input_name, write, date=None, allow_partial=False,
                 allow_batch_mismatch=False, root=None, timeout=600):
        calls.append({"file": input_name, "write": write, "allow_partial": allow_partial,
                      "allow_batch_mismatch": allow_batch_mismatch, "env_user": os.environ.get("FINANCE_USERNAME")})
        return _res(0, {"date": "2026-09-09", "source_records_raw": 68, "matched_rows": 68,
                        "cells_written_by_column": {"G": 68}, "critical_anomaly_count": 0,
                        "anomaly_counts": {}, "source_meta": {"batch_check": "OK"}})

    monkeypatch.setattr(app_server, "run_daily", fake_run)
    srv = app_server.ThreadingHTTPServer(("127.0.0.1", 0), app_server.Handler)
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    yield f"http://127.0.0.1:{srv.server_port}", calls
    srv.shutdown()


def _post(url, path, payload):
    req = urllib.request.Request(url + path, data=json.dumps(payload).encode(),
                                 headers={"Content-Type": "application/json"}, method="POST")
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read())


def _xlsx_bytes():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("xl/workbook.xml", "<workbook/>")
    return buf.getvalue()


def _multipart(filename, data):
    boundary = b"----card-audit-test"
    body = (b"--" + boundary + b"\r\n"
            + b'Content-Disposition: form-data; name="file"; filename="' + filename.encode() + b'"\r\n'
            + b"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
            + data + b"\r\n--" + boundary + b"--\r\n")
    return body, "multipart/form-data; boundary=" + boundary.decode()


def _post_raw(url, path, body, content_type):
    req = urllib.request.Request(url + path, data=body,
                                  headers={"Content-Type": content_type,
                                           "Content-Length": str(len(body))}, method="POST")
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read())


def test_api_files_does_not_expose_server_directory(server):
    url, _ = server
    with urllib.request.urlopen(url + "/api/files") as r:
        data = json.loads(r.read())
    assert data["files"] == []
    assert data["mode"] == "attachment"


def test_api_upload_creates_isolated_job(server):
    url, _ = server
    body, content_type = _multipart("收卡记录表-9.11.xlsx", _xlsx_bytes())
    out = _post_raw(url, "/api/upload", body, content_type)
    assert out["ok"] is True
    assert out["fileName"] == "收卡记录表-9.11.xlsx"
    assert out["jobId"]
    job = app_server.get_job(out["jobId"])
    assert (job.directory / job.input_name).read_bytes() == _xlsx_bytes()
    assert job.directory.parent.name == "jobs"


def test_api_upload_rejects_bad_extension_and_zip(server):
    url, _ = server
    for filename, data in (("bad.xls", b"not-xlsx"), ("bad.xlsx", b"not-a-zip"),
                           ("../escape.xlsx", _xlsx_bytes())):
        body, content_type = _multipart(filename, data)
        try:
            _post_raw(url, "/api/upload", body, content_type)
        except urllib.error.HTTPError as exc:
            assert exc.code == 400
        else:
            raise AssertionError(f"upload should fail: {filename}")


def test_api_check_and_generate_flags(server):
    url, calls = server
    body, content_type = _multipart("收卡记录表-9.10.xlsx", _xlsx_bytes())
    uploaded = _post_raw(url, "/api/upload", body, content_type)
    job_id = uploaded["jobId"]
    out = _post(url, "/api/check", {"jobId": job_id})
    assert out["kind"] == "ok" and calls[-1]["write"] is False
    out = _post(url, "/api/generate", {"jobId": job_id,
                                       "allowPartial": True, "allowBatchMismatch": True})
    assert out["kind"] == "ok"
    assert calls[-1]["write"] is True
    assert calls[-1]["allow_partial"] is True
    assert calls[-1]["allow_batch_mismatch"] is True


def test_api_credentials_memory_only(server):
    url, _ = server
    with urllib.request.urlopen(url + "/api/credentials") as r:
        before = json.loads(r.read())
    out = _post(url, "/api/credentials", {"username": "new-user", "password": "new-pass"})
    assert out["ok"] is True
    with urllib.request.urlopen(url + "/api/credentials") as r:
        after = json.loads(r.read())
    assert after["configured"] is True and after["username"] == "new-user"
    assert "password" not in after  # 密码永不下发
    assert _CREDS["password"] == "new-pass"  # 仅在内存


def test_run_daily_passes_credentials_to_subprocess(tmp_path, monkeypatch):
    (tmp_path / "收卡记录表-9.10.xlsx").write_bytes(b"x")
    seen = {}

    class FakeProc:
        returncode, stdout, stderr = 3, "", "[阻塞] 网站连接失败"

    def fake_run(cmd, cwd, env, timeout, capture_output, text, **kw):
        seen["env"] = env
        seen["cmd"] = cmd
        seen["kw"] = kw
        return FakeProc()

    monkeypatch.setattr(app_server.subprocess, "run", fake_run)
    monkeypatch.setitem(_CREDS, "username", "mem-user")
    monkeypatch.setitem(_CREDS, "password", "mem-pass")
    out = run_daily("收卡记录表-9.10.xlsx", write=False, root=tmp_path)
    assert out["exit_code"] == 3
    assert seen["env"]["FINANCE_USERNAME"] == "mem-user"
    assert seen["env"]["FINANCE_PASSWORD"] == "mem-pass"
    assert "--write" not in seen["cmd"]
    # Windows 部署适配：子进程强制 UTF-8，防止 GBK 控制台输出中文/emoji 崩溃
    assert seen["env"]["PYTHONIOENCODING"] == "utf-8"
    assert seen["kw"].get("encoding") == "utf-8"


def test_build_result_groups_anomaly_details():
    summary = {"anomaly_counts": {"target_account_not_found": 2},
               "cells_written_by_column": {}, "critical_anomaly_count": 2,
               "anomalies": [
                   {"kind": "target_account_not_found", "sheet": None, "row": None,
                    "account": "jgy***@***.com", "account_full": "jgy2024@outlook.com",
                    "detail": "目标表中未找到账号"},
                   {"kind": "target_account_not_found", "sheet": None, "row": None,
                    "account": "ab1***@***.com", "detail": "目标表中未找到账号"},
                   {"kind": "same_rate_keep_old_i", "sheet": "专加", "row": 353,
                    "account": "aj7***@***.com", "detail": "保留"}]}
    out = build_result(_res(0, summary), write=False)
    det = out["summary"]["anomalyDetails"]
    assert len(det["target_account_not_found"]) == 2
    # 有 account_full 用原始账号；没有时退回脱敏值，保证旧报告也能显示
    assert det["target_account_not_found"][0]["account"] == "jgy2024@outlook.com"
    assert det["target_account_not_found"][1]["account"] == "ab1***@***.com"
    assert det["same_rate_keep_old_i"][0]["row"] == 353


def test_build_result_uses_job_download_and_report_urls(tmp_path):
    job_id = "A" * 24
    out = app_server.build_result(_res(0, {
        "date": "2026-09-11", "source_records_raw": 1, "matched_rows": 1,
        "cells_written_by_column": {"G": 1}, "critical_anomaly_count": 0,
        "anomaly_counts": {}, "source_meta": {},
        "output_path": "/srv/job/收卡记录表-9.11-已同步.xlsx",
    }), write=True, job_id=job_id)
    assert out["summary"]["outputName"] == "收卡记录表-9.11-已同步.xlsx"
    assert out["summary"]["downloadUrl"] == f"/api/download/{job_id}"


def test_multipart_parser_handles_extra_form_field():
    boundary = "----x"
    body = (f"--{boundary}\r\nContent-Disposition: form-data; name=note\r\n\r\nn\r\n"
            f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="x.xlsx"\r\n'
            "Content-Type: application/octet-stream\r\n\r\nabc\r\n"
            f"--{boundary}--\r\n").encode()
    name, data = app_server._parse_multipart("multipart/form-data; boundary=" + boundary, body)
    assert name == "x.xlsx" and data == b"abc"


def test_build_result_maps_rate_deviation():
    summary = {
        "date": "2026-09-11", "source_records_raw": 3, "matched_rows": 3,
        "cells_written_by_column": {}, "critical_anomaly_count": 0,
        "anomaly_counts": {}, "anomalies": [], "source_meta": {},
        "rate_deviation": {
            "threshold": 0.5,
            "baselines": {"US": {"rate": 5.35, "count": 2, "sampleCount": 3}},
            "items": [{"account_full": "odd@x.com", "account": "odd***@***.com",
                       "country": "US", "rate": 6.1, "baseline": 5.35, "delta": 0.75}],
            "count": 1,
        },
    }
    out = build_result(_res(0, summary), write=False)
    assert out["summary"]["rateDeviation"]["count"] == 1
    assert out["summary"]["rateDeviation"]["items"][0]["account_full"] == "odd@x.com"


def test_server_version_is_v101():
    assert app_server.APP_VERSION == "V1.0.1"
    assert app_server.Handler.server_version == "CardAuditSync/V1.0.1"
