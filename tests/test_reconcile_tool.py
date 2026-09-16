import io
from pathlib import Path
from zipfile import ZipFile

import openpyxl
from openpyxl.styles import Alignment, PatternFill

from reconcile_tool.core import PERSON_TO_AGENT, parse_recharge_time, process_workbook


def make_book(path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "充值记录"
    headers = ["充值码", "充值人员", "充值时间", "充值状态", "充值码国家"]
    for col, value in enumerate(headers, 1):
        ws.cell(1, col, value)
    rows = [
        ["ABCDE123", "众远1", "Sun Jun 21 10:00:00 CST 2026", "成功", "UK"],
        ["123456789", "东东", "Sun Jun 21 09:00:00 CST 2026", "成功", "US"],
        ["FAILED", "一粒", "Sun Jun 21 08:00:00 CST 2026", "失败", "CA"],
    ]
    for r, values in enumerate(rows, 2):
        for c, value in enumerate(values, 1):
            cell = ws.cell(r, c, value)
            cell.fill = PatternFill("solid", fgColor="FFFF00")
            cell.alignment = Alignment(horizontal="left", vertical="top")
    # 另一个没有充值码列的工作表：应安全跳过，不报错
    other = wb.create_sheet("其他")
    other.append(["说明", "值"])
    other.append(["保留", 1])
    wb.save(path)


def test_process_matches_exe_behavior(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    make_book(source)

    summary = process_workbook(source, output)
    assert summary.output_path == output
    assert summary.total_deleted_failed_rows == 1
    assert summary.total_prefix_filled == 2
    assert summary.total_agent_filled == 2

    wb = openpyxl.load_workbook(output)
    ws = wb["充值记录"]
    headers = [cell.value for cell in ws[1]]
    assert headers == ["充值码", "充值码前五位", "代理", "充值人员", "充值时间", "充值状态", "充值码汇率"]
    # 按充值时间升序：09:00 在前，10:00 在后；失败行已删除
    assert ws.cell(2, 1).value == "123456789"
    assert ws.cell(2, 2).value == "12345"
    assert ws.cell(2, 3).value == PERSON_TO_AGENT["东东"]
    assert ws.cell(3, 1).value == "ABCDE123"
    assert ws.cell(3, 2).value == "ABCDE"
    assert ws.cell(3, 3).value == PERSON_TO_AGENT["众远1"]
    assert ws.max_row == 3
    assert ws.auto_filter.ref == "A1:G3"
    for row in ws.iter_rows():
        for cell in row:
            assert cell.alignment.horizontal == "center"
            assert cell.alignment.vertical == "center"


def test_new_recharge_people_map_to_expected_agents(tmp_path):
    expected = {
        "先锋": "先锋",
        "橙立": "宇宙",
        "Lucky": "Lucky",
        "龙骧": "龙骧",
    }
    for person, agent in expected.items():
        assert PERSON_TO_AGENT[person] == agent

    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["充值码", "充值人员", "充值时间", "充值状态"])
    for index, person in enumerate(expected, 1):
        ws.append([f"CODE{index:05d}", person, None, "成功"])
    wb.save(source)

    process_workbook(source, output)
    result = openpyxl.load_workbook(output).active
    for row, agent in enumerate(expected.values(), 2):
        assert result.cell(row, 3).value == agent


def test_all_output_sheets_freeze_first_row(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    make_book(source)

    process_workbook(source, output)

    workbook = openpyxl.load_workbook(output)
    assert workbook.sheetnames == ["充值记录", "其他"]
    assert all(ws.freeze_panes == "A2" for ws in workbook.worksheets)


def test_unknown_person_is_left_blank_and_existing_prefix_is_skipped(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["充值码", "充值人员", "充值时间", "充值状态"])
    ws.append(["ABCDEF", "未知人员", None, "成功"])
    wb.save(source)
    summary = process_workbook(source, output)
    assert summary.total_prefix_filled == 1
    assert summary.total_agent_filled == 0
    ws2 = openpyxl.load_workbook(output)[ws.title]
    assert ws2.cell(2, 2).value == "ABCDE"  # prefix is five chars
    assert ws2.cell(2, 3).value is None


def test_existing_prefix_column_is_not_inserted_again(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["充值码", "充值码前五位", "代理", "充值人员"])
    ws.append(["ABCDEF", "ABCDE", "一粒", "一粒"])
    wb.save(source)
    summary = process_workbook(source, output)
    assert summary.sheets[0].skipped_reason == "目标列已存在"
    ws2 = openpyxl.load_workbook(output)[ws.title]
    assert [c.value for c in ws2[1]] == ["充值码", "充值码前五位", "代理", "充值人员"]


def test_output_defaults_to_with_prefix(tmp_path):
    source = tmp_path / "未充值.xlsx"
    make_book(source)
    summary = process_workbook(source)
    assert summary.output_path == tmp_path / "未充值_with_prefix.xlsx"
    assert summary.output_path.exists()


def test_invalid_upload_is_not_treated_as_workbook(tmp_path):
    from reconcile_tool.webapp import validate_xlsx_bytes

    try:
        validate_xlsx_bytes(b"not a zip")
    except ValueError as exc:
        assert "xlsx" in str(exc)
    else:
        raise AssertionError("invalid bytes should be rejected")


def test_parse_recharge_time_supports_plain_timestamp_without_timezone():
    parsed = parse_recharge_time("Sun Jun 21 09:09:39 2026")
    assert parsed.year == 2026
    assert parsed.hour == 9
    assert parsed.minute == 9


def test_validate_xlsx_rejects_backslash_zip_traversal():
    from reconcile_tool.webapp import validate_xlsx_bytes

    payload = io.BytesIO()
    with ZipFile(payload, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("xl/workbook.xml", "<workbook/>")
        archive.writestr(r"xl\\..\\outside.txt", "unsafe")

    try:
        validate_xlsx_bytes(payload.getvalue())
    except ValueError as exc:
        assert "不安全" in str(exc)
    else:
        raise AssertionError("backslash traversal should be rejected")


def test_failed_processing_job_is_removed(tmp_path, monkeypatch):
    from fastapi.testclient import TestClient
    import reconcile_tool.webapp as web

    source = tmp_path / "input.xlsx"
    make_book(source)
    job_root = tmp_path / "jobs"
    monkeypatch.setattr(web, "JOB_ROOT", job_root)

    def fail_process(*args, **kwargs):
        raise ValueError("工作簿损坏")

    monkeypatch.setattr(web, "process_workbook", fail_process)
    response = TestClient(web.app).post(
        "/api/process",
        files={"file": ("账单.xlsx", source.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert response.status_code == 400
    assert list(job_root.glob("job-*")) == []


def test_reconcile_page_has_top_left_home_link():
    from reconcile_tool.webapp import index

    html = index()
    assert '<a class="back-home-button" href="https://taxtool.top">← 返回主页</a>' in html
    assert "返回财务工具中心" not in html
    assert "不会运行 Windows 程序" not in html
    css = (Path(__file__).parents[1] / "reconcile_tool" / "static" / "styles.css").read_text(encoding="utf-8")
    assert ".back-home-button" in css


def test_index_declares_a_favicon_to_avoid_missing_resource_request():
    from reconcile_tool.webapp import index

    assert 'rel="icon"' in index()


def test_webapp_process_endpoint_and_download(tmp_path, monkeypatch):
    from fastapi.testclient import TestClient
    import reconcile_tool.webapp as web

    source = tmp_path / "input.xlsx"
    make_book(source)
    monkeypatch.setattr(web, "JOB_ROOT", tmp_path / "jobs")
    client = TestClient(web.app)
    with source.open("rb") as fh:
        response = client.post("/api/process", files={"file": ("账单.xlsx", fh, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert response.status_code == 200, response.text
    data = response.json()
    assert data["ok"] is True
    assert data["summary"]["totals"]["deletedFailedRows"] == 1
    download = client.get(data["downloadUrl"])
    assert download.status_code == 200
    from urllib.parse import unquote
    disposition = unquote(download.headers["content-disposition"])
    assert disposition.endswith("账单_with_prefix.xlsx")
    assert download.content[:2] == b"PK"


def test_webapp_rejects_disallowed_filename_and_zip(tmp_path, monkeypatch):
    from fastapi.testclient import TestClient
    import reconcile_tool.webapp as web

    monkeypatch.setattr(web, "JOB_ROOT", tmp_path / "jobs")
    client = TestClient(web.app)
    response = client.post("/api/process", files={"file": ("bad.xls", b"not-xlsx", "application/octet-stream")})
    assert response.status_code == 400
    assert "xlsx" in response.json()["detail"]
