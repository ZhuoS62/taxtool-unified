"""收卡记录同步助手 · 本机/服务器网页服务。

当前部署形态：
  - 浏览器以 multipart/form-data 上传一个 Excel .xlsx 附件；
  - 每次上传使用独立临时任务目录；
  - 调用现有 card_audit_sync.daily 做 dry-run 检查或 --write 生成；
  - 生成文件通过浏览器下载；任务文件定期自动清理；
  - 默认只监听 127.0.0.1，接入域名时由 Nginx/HTTPS 反向代理；
  - 不实现任何 WPS 云端写入，上传的原始附件不被覆盖。
"""
from __future__ import annotations

import datetime as dt
import email
import io
import json
import os
import posixpath
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
import zipfile
from dataclasses import dataclass
from email import policy
from email.parser import BytesParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse

ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "prototype"
PORT = 4173
HOST = "127.0.0.1"
DAILY_TIMEOUT = 600  # 网站重连 20 次 × 2 秒 + 采集与写校验，留足余量
DEFAULT_MAX_UPLOAD_BYTES = 20 * 1024 * 1024
DEFAULT_JOB_TTL_SECONDS = 6 * 60 * 60
APP_VERSION = "V1.0.1"
JOB_ID_RE = re.compile(r"^[A-Za-z0-9_-]{16,64}$")

CONTENT_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "text/javascript; charset=utf-8",
    ".png": "image/png",
    ".svg": "image/svg+xml",
    ".json": "application/json; charset=utf-8",
}

# 本次进程内存中的网站凭据；服务器环境文件/环境变量优先，页面修改不会落盘。
_CREDS = {"username": None, "password": None}


@dataclass
class UploadJob:
    job_id: str
    directory: Path
    original_name: str
    input_name: str
    created_at: float
    last_result: dict | None = None
    output_name: str | None = None


_JOBS: dict[str, UploadJob] = {}
_JOBS_LOCK = threading.RLock()


def _int_env(name: str, default: int, minimum: int = 1) -> int:
    raw = os.environ.get(name)
    if not raw:
        return default
    try:
        return max(minimum, int(raw))
    except ValueError:
        return default


def max_upload_bytes() -> int:
    return _int_env("CARD_AUDIT_MAX_UPLOAD_BYTES", DEFAULT_MAX_UPLOAD_BYTES)


def job_ttl_seconds() -> int:
    return _int_env("CARD_AUDIT_JOB_TTL_SECONDS", DEFAULT_JOB_TTL_SECONDS)


def jobs_root() -> Path:
    configured = os.environ.get("CARD_AUDIT_UPLOAD_ROOT")
    return Path(configured).expanduser().resolve() if configured else (ROOT / "runtime" / "jobs")


def load_dotenv(path: Path = ROOT / ".env") -> None:
    """极简 .env 读取（KEY=VALUE，# 注释）。已存在的环境变量优先。"""
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        os.environ.setdefault(key.strip(), value.strip())
    _CREDS["username"] = _CREDS["username"] or os.environ.get("FINANCE_USERNAME")
    _CREDS["password"] = _CREDS["password"] or os.environ.get("FINANCE_PASSWORD")


def is_processable(name: str) -> bool:
    """兼容本机旧模式的文件过滤；服务器附件模式不向网页列出目录文件。"""
    if not name.endswith(".xlsx") or name.startswith("~$") or name.startswith(".~"):
        return False
    excluded = ("-已同步", "-已完成", "本地测试副本")
    return not any(mark in name for mark in excluded)


def infer_file_date(name: str):
    """从 收卡记录表-M.D.xlsx 推断业务日 = 文件日 - 1（与 daily.py 一致）。"""
    m = re.search(r"收卡记录表[-_](\d{1,2})\.(\d{1,2})", name)
    if not m:
        return None
    today = dt.date.today()
    try:
        file_day = dt.date(today.year, int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None
    if (file_day - today).days > 1:
        file_day = dt.date(today.year - 1, file_day.month, file_day.day)
    return (file_day - dt.timedelta(days=1)).isoformat()


def job_business_date(job: UploadJob) -> str:
    """优先使用文件名日期；任意文件名则固定为上传日期的前一天。"""
    if (job.directory / ".sample").exists():
        return "2026-09-08"
    inferred = infer_file_date(job.original_name)
    if inferred:
        return inferred
    uploaded = dt.datetime.fromtimestamp(job.created_at).date()
    return (uploaded - dt.timedelta(days=1)).isoformat()


def list_workbooks(root: Path = ROOT):
    """本机旧模式辅助函数；不被服务器附件页面使用。"""
    out = []
    for p in sorted(root.glob("*.xlsx"), key=lambda x: x.stat().st_mtime, reverse=True):
        if not is_processable(p.name):
            continue
        st = p.stat()
        out.append({
            "name": p.name,
            "size": st.st_size,
            "mtime": dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
            "businessDate": infer_file_date(p.name),
        })
    return out


def safe_workbook_path(name: str, root: Path = ROOT) -> Path:
    """只允许指定目录下的可处理 xlsx，杜绝路径穿越与派生物误处理。"""
    if not name or name != os.path.basename(name) or not is_processable(name):
        raise ValueError(f"文件名不合法或不允许处理: {name!r}")
    p = (Path(root).resolve() / name).resolve()
    if p.parent != Path(root).resolve() or not p.exists():
        raise ValueError(f"文件不存在: {name!r}")
    return p


def run_daily(input_name: str, write: bool, date: str | None = None,
              allow_partial: bool = False, allow_batch_mismatch: bool = False,
              root: Path = ROOT, timeout: int = DAILY_TIMEOUT) -> dict:
    """调用 daily 入口；返回 {exit_code, stdout, stderr, summary, report_md}。"""
    workbook = safe_workbook_path(input_name, root)
    report_dir = Path(root) / "reports" / f"run-{dt.datetime.now():%Y%m%d-%H%M%S}-{secrets.token_hex(3)}"
    report_dir.mkdir(parents=True, exist_ok=True)
    cmd = [sys.executable, "-m", "card_audit_sync.daily", str(workbook),
           "--report-dir", str(report_dir)]
    if date:
        cmd += ["--date", date]
    if write:
        cmd.append("--write")
    if allow_partial:
        cmd.append("--allow-partial")
    if allow_batch_mismatch:
        cmd.append("--allow-batch-mismatch")

    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    if _CREDS["username"]:
        env["FINANCE_USERNAME"] = _CREDS["username"]
    if _CREDS["password"]:
        env["FINANCE_PASSWORD"] = _CREDS["password"]

    try:
        proc = subprocess.run(cmd, cwd=ROOT, env=env, timeout=timeout,
                              capture_output=True, text=True, encoding="utf-8",
                              errors="replace")
    except subprocess.TimeoutExpired:
        return {"exit_code": 98, "stdout": "", "stderr": "处理超时（超过 10 分钟），已中止",
                "summary": None, "report_md": None}

    summary = None
    report_md = None
    jsons = sorted(report_dir.glob("*.json"))
    if jsons:
        try:
            summary = json.loads(jsons[-1].read_text(encoding="utf-8"))
        except (OSError, ValueError):
            summary = None
    mds = sorted(report_dir.glob("*.md"))
    if mds:
        report_md = str(mds[-1])
    return {"exit_code": proc.returncode, "stdout": proc.stdout, "stderr": proc.stderr,
            "summary": summary, "report_md": report_md}


def _job_meta(job: UploadJob) -> dict:
    output_name = job.output_name
    if not output_name or not (job.directory / output_name).is_file():
        generated = sorted(job.directory.glob("*-已同步.xlsx"),
                           key=lambda path: path.stat().st_mtime)
        output_name = generated[-1].name if generated else None
        if output_name:
            with _JOBS_LOCK:
                job.output_name = output_name
    return {
        "jobId": job.job_id,
        "fileName": job.original_name,
        "size": (job.directory / job.input_name).stat().st_size if (job.directory / job.input_name).exists() else 0,
        "businessDate": job_business_date(job),
        "createdAt": dt.datetime.fromtimestamp(job.created_at).isoformat(timespec="seconds"),
        "state": "generated" if output_name else ("checked" if job.last_result else "uploaded"),
        "outputName": output_name,
        "downloadUrl": (f"/api/download/{quote(job.job_id, safe='')}"
                         if output_name else None),
    }


def _valid_job_id(job_id: str) -> bool:
    return bool(job_id and JOB_ID_RE.fullmatch(job_id))


def _cleanup_jobs() -> None:
    root = jobs_root()
    if not root.exists():
        return
    cutoff = time.time() - job_ttl_seconds()
    for directory in root.iterdir():
        if not directory.is_dir() or not directory.name.startswith("job-"):
            continue
        try:
            old = directory.stat().st_mtime < cutoff
        except OSError:
            continue
        if not old:
            continue
        with _JOBS_LOCK:
            # mkdtemp 目录名为 job-<id>-<随机后缀>；按目录路径查找，
            # 避免只切字符串导致过期任务长期留在内存映射中。
            stale_ids = [job_id for job_id, job in _JOBS.items()
                         if job.directory.resolve() == directory.resolve()]
            for job_id in stale_ids:
                _JOBS.pop(job_id, None)
        shutil.rmtree(directory, ignore_errors=True)


def _safe_upload_filename(name: str) -> str:
    """清理浏览器传来的附件名，只保留一个 .xlsx basename。"""
    if not name:
        raise ValueError("没有收到附件文件名")
    # 浏览器通常会只发送 basename；若请求仍带路径，直接拒绝，不能静默剥离，
    # 否则攻击者可借路径伪装上传到达不应接受的文件名。
    if "/" in name or "\\" in name:
        raise ValueError("附件文件名不能包含路径")
    name = unicodedata.normalize("NFC", name).strip()
    if not name or name in {".", ".."} or len(name) > 160:
        raise ValueError("附件文件名不合法")
    if any(ord(ch) < 32 for ch in name) or any(ch in '<>:"|?*' for ch in name):
        raise ValueError("附件文件名包含不允许的字符")
    if not name.lower().endswith(".xlsx"):
        raise ValueError("只允许上传 .xlsx 格式的 Excel 文件")
    if not is_processable(name):
        raise ValueError("请上传原始 Excel 文件，不要上传已同步文件或锁文件")
    return name


def _validate_xlsx_bytes(data: bytes) -> None:
    if not data:
        raise ValueError("附件为空")
    if len(data) > max_upload_bytes():
        raise ValueError(f"附件超过大小限制（最多 {max_upload_bytes() // 1024 // 1024} MB）")
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = archive.namelist()
            required = {"[Content_Types].xml", "xl/workbook.xml"}
            if not required.issubset(names):
                raise ValueError("附件不是有效的 .xlsx 工作簿")
            total_uncompressed = 0
            for info in archive.infolist():
                normalized = posixpath.normpath(info.filename)
                if ("\x00" in info.filename or info.filename.startswith("/")
                        or normalized == ".." or normalized.startswith("../")):
                    raise ValueError("附件包含不安全的压缩包路径")
                total_uncompressed += info.file_size
                if info.file_size > 50 * 1024 * 1024 or total_uncompressed > 100 * 1024 * 1024:
                    raise ValueError("附件解压后大小异常，已拒绝")
            if archive.testzip() is not None:
                raise ValueError("附件压缩内容损坏，无法读取")
    except zipfile.BadZipFile as exc:
        raise ValueError("附件不是有效的 .xlsx 工作簿") from exc


def _parse_multipart(content_type: str, body: bytes) -> tuple[str, bytes]:
    match = re.search(r"boundary=(?:\"([^\"]+)\"|([^;\s]+))", content_type, re.I)
    if not match:
        raise ValueError("上传请求缺少 multipart boundary")
    boundary = (match.group(1) or match.group(2)).encode("utf-8")
    delimiter = b"--" + boundary
    for chunk in body.split(delimiter)[1:]:
        if chunk.startswith(b"--"):
            break
        chunk = chunk.strip(b"\r\n")
        if b"\r\n\r\n" not in chunk:
            continue
        raw_headers, payload = chunk.split(b"\r\n\r\n", 1)
        message = BytesParser(policy=policy.default).parsebytes(raw_headers + b"\r\n\r\n")
        disposition = message.get("Content-Disposition", "")
        field_name = message.get_param("name", header="content-disposition")
        if field_name != "file":
            continue
        filename = message.get_filename() or ""
        return filename, payload.rstrip(b"\r\n")
    raise ValueError("没有收到名为 file 的 Excel 附件")


def create_upload_job(filename: str, data: bytes) -> UploadJob:
    _cleanup_jobs()
    original_name = _safe_upload_filename(filename)
    _validate_xlsx_bytes(data)
    root = jobs_root()
    root.mkdir(parents=True, exist_ok=True)
    try:
        root.chmod(0o700)
    except OSError:
        pass
    for _ in range(5):
        job_id = secrets.token_urlsafe(18).replace("-", "_")
        directory = Path(tempfile.mkdtemp(prefix=f"job-{job_id}-", dir=root))
        try:
            directory.chmod(0o700)
        except OSError:
            pass
        input_path = directory / original_name
        try:
            with input_path.open("xb") as f:
                f.write(data)
            try:
                input_path.chmod(0o600)
            except OSError:
                pass
        except Exception:
            shutil.rmtree(directory, ignore_errors=True)
            raise
        job = UploadJob(job_id=job_id, directory=directory,
                        original_name=original_name, input_name=original_name,
                        created_at=time.time())
        with _JOBS_LOCK:
            if job_id in _JOBS:
                shutil.rmtree(directory, ignore_errors=True)
                continue
            _JOBS[job_id] = job
        return job
    raise RuntimeError("无法创建上传任务，请稍后重试")


def get_job(job_id: str) -> UploadJob:
    if not _valid_job_id(job_id):
        raise ValueError("任务编号不合法")
    with _JOBS_LOCK:
        job = _JOBS.get(job_id)
    if job is None:
        # 服务重启后内存映射会丢失，但任务目录和已生成文件仍然存在；
        # 从磁盘恢复任务，避免用户看到“生成中”后重启页面就无法下载。
        candidates = sorted(jobs_root().glob(f"job-{job_id}-*"),
                            key=lambda path: path.stat().st_mtime,
                            reverse=True)
        if candidates:
            directory = candidates[0]
            inputs = sorted(
                p for p in directory.iterdir()
                if p.is_file() and p.suffix.lower() == ".xlsx"
                and "-已同步" not in p.name and "-已完成" not in p.name
            )
            outputs = sorted(directory.glob("*-已同步.xlsx"),
                             key=lambda path: path.stat().st_mtime,
                             reverse=True)
            if inputs:
                job = UploadJob(
                    job_id=job_id,
                    directory=directory,
                    original_name=inputs[0].name,
                    input_name=inputs[0].name,
                    created_at=directory.stat().st_mtime,
                    output_name=outputs[0].name if outputs else None,
                )
                with _JOBS_LOCK:
                    _JOBS[job_id] = job
    if job is None or not job.directory.is_dir():
        raise ValueError("上传任务不存在或已过期，请重新上传附件")
    return job


def run_job(job_id: str, write: bool, date: str | None = None,
            allow_partial: bool = False, allow_batch_mismatch: bool = False) -> dict:
    job = get_job(job_id)
    if (job.directory / ".sample").exists():
        from card_audit_sync import source_adapter, sync

        records = source_adapter.load_fixture(str(STATIC_DIR / "sample-source.json"))
        output = job.directory / "示例收卡记录表-已同步.xlsx"
        summary = sync.run_sync(
            str(job.directory / job.input_name), records, job_business_date(job),
            apply_local=write, output_path=str(output) if write else None,
            report_dir=str(job.directory / "reports"),
        )
        result = {"exit_code": 4 if summary["final_result"] == "blocked" else 0, "summary": summary}
    else:
        result = run_daily(job.input_name, write=write, date=date,
                           allow_partial=allow_partial,
                           allow_batch_mismatch=allow_batch_mismatch,
                           root=job.directory)
    page_result = build_result(result, write=write, job_id=job_id)
    with _JOBS_LOCK:
        job.last_result = page_result
        summary = page_result.get("summary") or {}
        if summary.get("outputName"):
            job.output_name = summary["outputName"]
    return page_result


def build_result(res: dict, write: bool, job_id: str | None = None) -> dict:
    """把 daily 退出码 + 报告映射成前端结构；不向浏览器暴露服务器绝对路径。"""
    code, summary = res.get("exit_code"), res.get("summary")
    out = {"exitCode": code, "write": write, "summary": None,
           "message": "", "reportFile": None}

    if code == 3:
        out["kind"] = "site-unavailable"
        out["message"] = (res.get("stderr") or "").strip() or "网站连接失败"
        return out
    if code == 2:
        out["kind"] = "input-error"
        out["message"] = (res.get("stderr") or "").strip() or "输入参数有误"
        return out
    if code == 98:
        out["kind"] = "site-unavailable"
        out["message"] = res.get("stderr") or "处理超时"
        return out
    if summary is None:
        out["kind"] = "internal-error"
        out["message"] = "脚本未产出报告，请查看服务器日志"
        return out

    cells = summary.get("cells_written_by_column") or {}
    anomaly_counts = summary.get("anomaly_counts") or {}
    anomaly_details = {}
    for a in summary.get("anomalies") or []:
        anomaly_details.setdefault(a.get("kind", "unknown"), []).append({
            "account": a.get("account_full") or a.get("account") or "（无账号）",
            "sheet": a.get("sheet"),
            "row": a.get("row"),
            "detail": a.get("detail") or "",
        })
    output_path = summary.get("output_path")
    report_path = res.get("report_md")
    page_summary = {
        "businessDate": summary.get("date"),
        "sourceRecords": summary.get("source_records_raw", 0),
        "matchedRows": summary.get("matched_rows", 0),
        "cellsG": cells.get("G", 0), "cellsH": cells.get("H", 0), "cellsI": cells.get("I", 0),
        "criticalAnomalies": summary.get("critical_anomaly_count", 0),
        "anomalyCounts": anomaly_counts,
        "anomalyDetails": anomaly_details,
        "rateDeviation": summary.get("rate_deviation") or {
            "threshold": 0.5, "basis": "website_avg_rate",
            "baselines": {}, "items": [], "count": 0},
        "batchCheck": (summary.get("source_meta") or {}).get("batch_check", ""),
        "outputPath": Path(output_path).name if output_path else None,
        "outputName": Path(output_path).name if output_path else None,
        "finalResult": summary.get("final_result"),
        "forcedRelease": summary.get("forced_release", False),
        "applyError": summary.get("apply_error"),
    }
    if job_id:
        page_summary["downloadUrl"] = f"/api/download/{quote(job_id, safe='')}"
        if report_path:
            page_summary["reportUrl"] = f"/api/report/{quote(job_id, safe='')}"
    out["summary"] = page_summary
    if code == 5:
        out["kind"] = "batch-mismatch"
        batch_check = page_summary.get("batchCheck") or ""
        out["message"] = (batch_check.removeprefix("MISMATCH: ")
                          or (res.get("stderr") or "").strip()
                          or "网站批次与本次处理日期不匹配，已阻断生成")
    elif code == 4:
        out["kind"] = "blocked"
        out["message"] = (summary.get("apply_error")
                          or (res.get("stderr") or "").strip()
                          or "存在关键异常，已按安全规则阻断")
    else:
        out["kind"] = "ok"
    return out


class Handler(BaseHTTPRequestHandler):
    server_version = f"CardAuditSync/{APP_VERSION}"

    def log_message(self, fmt, *args):
        # 不记录请求体、账号、密码或附件内容。
        sys.stderr.write("[web] %s\n" % (fmt % args))

    # ---------- response/body helpers ----------
    def _json(self, obj, status=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _error(self, message: str, status=400, kind="input-error"):
        self._json({"kind": kind, "message": message, "exitCode": status}, status=status)

    def _read_body(self, limit: int) -> bytes:
        raw_length = self.headers.get("Content-Length")
        try:
            length = int(raw_length) if raw_length is not None else -1
        except ValueError:
            raise ValueError("请求长度不合法")
        if length < 0:
            raise ValueError("请求缺少 Content-Length")
        if length > limit:
            raise ValueError(f"请求超过大小限制（最多 {limit // 1024 // 1024} MB）")
        return self.rfile.read(length)

    def _json_body(self) -> dict:
        body = self._read_body(256 * 1024)
        try:
            value = json.loads(body.decode("utf-8"))
        except (ValueError, UnicodeDecodeError) as exc:
            raise ValueError("请求 JSON 格式不正确") from exc
        if not isinstance(value, dict):
            raise ValueError("请求内容必须是 JSON 对象")
        return value

    def _static(self, path: str):
        rel = "index.html" if path in ("/", "") else path.lstrip("/")
        target = (STATIC_DIR / rel).resolve()
        if STATIC_DIR not in target.parents or not target.is_file():
            self.send_error(404)
            return
        data = target.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", CONTENT_TYPES.get(target.suffix, "application/octet-stream"))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _send_file(self, path: Path, download_name: str, content_type: str):
        data = path.read_bytes()
        disposition = f"attachment; filename*=UTF-8''{quote(download_name)}"
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", disposition)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    # ---------- routes ----------
    def do_GET(self):
        _cleanup_jobs()
        path = urlparse(self.path).path
        if path == "/favicon.ico":
            self.send_response(204)
            self.end_headers()
            return
        if path == "/api/health":
            self._json({"ok": True, "mode": "attachment", "version": self.server_version})
            return
        if path == "/api/files":
            # 附件模式不列出服务器目录，避免泄露文件名。
            self._json({"files": [], "mode": "attachment", "message": "请上传 Excel 附件"})
            return
        if path == "/api/credentials":
            self._json({"configured": bool(_CREDS["username"] and _CREDS["password"]),
                        "username": _CREDS["username"] or ""})
            return
        if path.startswith("/api/job/"):
            try:
                job = get_job(unquote(path.removeprefix("/api/job/")))
                self._json(_job_meta(job))
            except ValueError as e:
                self._error(str(e), 404)
            return
        if path.startswith("/api/download/"):
            try:
                job = get_job(unquote(path.removeprefix("/api/download/")))
                if not job.output_name:
                    raise ValueError("该任务还没有生成文件")
                target = (job.directory / job.output_name).resolve()
                if target.parent != job.directory.resolve() or not target.is_file():
                    raise ValueError("生成文件不存在或已过期")
                self._send_file(target, job.output_name,
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except ValueError as e:
                self._error(str(e), 404)
            return
        if path.startswith("/api/report/"):
            try:
                job = get_job(unquote(path.removeprefix("/api/report/")))
                reports = sorted((job.directory / "reports").glob("*.md"))
                if not reports:
                    raise ValueError("该任务没有报告")
                self._send_file(reports[-1], f"{job.original_name}-检查报告.md", "text/markdown; charset=utf-8")
            except ValueError as e:
                self._error(str(e), 404)
            return
        if path.startswith("/api/"):
            self.send_error(404)
            return
        self._static(path)

    def do_POST(self):
        _cleanup_jobs()
        path = urlparse(self.path).path
        try:
            if path == "/api/sample":
                job = create_upload_job("示例收卡记录表.xlsx", (STATIC_DIR / "sample.xlsx").read_bytes())
                (job.directory / ".sample").touch()
                self._json({"ok": True, **_job_meta(job), "message": "已载入虚构记录及模拟审计来源"})
                return
            if path == "/api/upload":
                content_type = self.headers.get("Content-Type", "")
                if not content_type.lower().startswith("multipart/form-data"):
                    raise ValueError("上传请求必须使用 multipart/form-data")
                body = self._read_body(max_upload_bytes() + 512 * 1024)
                filename, data = _parse_multipart(content_type, body)
                job = create_upload_job(filename, data)
                self._json({"ok": True, **_job_meta(job),
                            "message": "附件已上传，可以开始检查"})
                return

            data = self._json_body()
            if path == "/api/check":
                job_id = data.get("jobId")
                if job_id:
                    self._json(run_job(job_id, write=False, date=data.get("date") or None))
                else:
                    # 兼容本机旧页面；正式附件页面只发送 jobId。
                    res = run_daily(data.get("file", ""), write=False, date=data.get("date") or None)
                    self._json(build_result(res, write=False))
            elif path == "/api/generate":
                job_id = data.get("jobId")
                if not job_id:
                    raise ValueError("缺少上传任务编号")
                self._json(run_job(job_id, write=True, date=data.get("date") or None,
                                   allow_partial=bool(data.get("allowPartial")),
                                   allow_batch_mismatch=bool(data.get("allowBatchMismatch"))))
            elif path == "/api/credentials":
                user, pwd = (data.get("username") or "").strip(), data.get("password") or ""
                if not user or not pwd:
                    raise ValueError("用户名和密码都需要填写")
                _CREDS["username"], _CREDS["password"] = user, pwd
                self._json({"ok": True})
            else:
                self.send_error(404)
        except ValueError as e:
            self._error(str(e), 400)
        except RuntimeError as e:
            self._error(str(e), 500, "internal-error")
        except Exception as e:
            # 页面只收到通用错误；详细堆栈留在服务端日志，且不含请求体。
            self._error(f"服务器内部错误: {type(e).__name__}", 500, "internal-error")


def _server_host_port() -> tuple[str, int]:
    host = os.environ.get("APP_HOST", HOST)
    port = _int_env("APP_PORT", PORT)
    return host, port


def main():
    load_dotenv()
    host, port = _server_host_port()
    jobs_root().mkdir(parents=True, exist_ok=True)
    try:
        jobs_root().chmod(0o700)
    except OSError:
        pass
    ThreadingHTTPServer.allow_reuse_address = True
    ThreadingHTTPServer.daemon_threads = True
    try:
        server = ThreadingHTTPServer((host, port), Handler)
    except OSError as e:
        if getattr(e, "errno", None) in (48, 98):  # macOS / Linux: address in use
            print(f"端口 {port} 已被占用：服务很可能已经在运行。")
            print(f"请直接在浏览器打开 http://{host}:{port}/ 使用；")
            print("如需重启，先找到已开着的终端窗口按 Control+C 停止，再重新运行本命令。")
            sys.exit(1)
        raise
    print(f"收卡记录同步助手已启动: http://{host}:{port}/")
    print("附件模式：上传文件后在服务器临时处理；任务文件会自动清理。")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
