"""对账处理在线网页服务：上传 Excel，执行充值码前五位/代理整理，下载结果。"""
from __future__ import annotations

import io
import json
import os
import secrets
import shutil
import time
import zipfile
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from openpyxl.utils.exceptions import InvalidFileException

from .core import ProcessSummary, process_workbook
from . import __version__

ROOT = Path(__file__).resolve().parent.parent
STATIC = Path(__file__).resolve().parent / "static"
JOB_ROOT = Path(os.environ.get("RECON_JOB_ROOT", str(ROOT / "runtime" / "reconcile_jobs"))).expanduser().resolve()
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
JOB_TTL_SECONDS = 6 * 60 * 60

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None, title="对账处理")


def validate_xlsx_bytes(data: bytes) -> None:
    if not data:
        raise ValueError("附件为空")
    if len(data) > MAX_UPLOAD_BYTES:
        raise ValueError("附件超过 20 MB 限制")
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = set(archive.namelist())
            if "[Content_Types].xml" not in names or "xl/workbook.xml" not in names:
                raise ValueError("附件不是有效的 .xlsx 工作簿")
            if archive.testzip() is not None:
                raise ValueError("附件压缩内容损坏")
            total = 0
            for info in archive.infolist():
                normalized_name = info.filename.replace("\\", "/")
                parts = normalized_name.split("/")
                if (normalized_name.startswith("/") or ".." in parts
                        or (parts and ":" in parts[0])):
                    raise ValueError("附件包含不安全的压缩包路径")
                total += info.file_size
                if info.file_size > 50 * 1024 * 1024 or total > 100 * 1024 * 1024:
                    raise ValueError("附件解压后大小异常")
    except zipfile.BadZipFile as exc:
        raise ValueError("附件不是有效的 .xlsx 工作簿") from exc


def _safe_filename(name: str | None) -> str:
    name = (name or "").replace("\\", "/").rsplit("/", 1)[-1].strip()
    if not name or len(name) > 160:
        raise ValueError("附件文件名不合法")
    if not name.lower().endswith(".xlsx"):
        raise ValueError("只支持 .xlsx 格式")
    if any(ord(c) < 32 for c in name) or any(c in '<>:"|?*' for c in name):
        raise ValueError("附件文件名包含不允许的字符")
    if any(mark in name for mark in ("-已同步", "-已完成", "本地测试副本")):
        raise ValueError("请上传原始文件，不要上传已同步文件或测试副本")
    return name


def _cleanup() -> None:
    if not JOB_ROOT.exists():
        return
    cutoff = time.time() - JOB_TTL_SECONDS
    for p in JOB_ROOT.iterdir():
        try:
            if p.is_dir() and p.name.startswith("job-") and p.stat().st_mtime < cutoff:
                shutil.rmtree(p, ignore_errors=True)
        except OSError:
            continue


def _job_dir(job_id: str) -> Path:
    if not job_id or not job_id.startswith("job-") or "/" in job_id or "\\" in job_id or ".." in job_id:
        raise HTTPException(status_code=404, detail="任务不存在")
    p = (JOB_ROOT / job_id).resolve()
    if p.parent != JOB_ROOT or not p.is_dir():
        raise HTTPException(status_code=404, detail="任务不存在或已过期")
    return p


def _read_summary(path: Path) -> dict[str, Any]:
    import json
    return json.loads(path.read_text(encoding="utf-8"))


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return (STATIC / "index.html").read_text(encoding="utf-8")


@app.get("/sample.xlsx")
def sample():
    return FileResponse(STATIC / "sample.xlsx")


@app.get("/styles.css")
def styles() -> FileResponse:
    return FileResponse(STATIC / "styles.css", media_type="text/css")


@app.get("/app.js")
def script() -> FileResponse:
    return FileResponse(STATIC / "app.js", media_type="text/javascript")


@app.get("/api/health")
def health() -> dict[str, Any]:
    return {"ok": True, "tool": "reconcile", "version": __version__}


@app.post("/api/process")
async def process(file: UploadFile = File(...)) -> dict[str, Any]:
    _cleanup()
    directory: Path | None = None
    try:
        filename = _safe_filename(file.filename)
        data = await file.read(MAX_UPLOAD_BYTES + 1)
        validate_xlsx_bytes(data)
        JOB_ROOT.mkdir(parents=True, exist_ok=True)
        JOB_ROOT.chmod(0o700)
        job_id = "job-" + secrets.token_urlsafe(18).replace("-", "_")
        directory = JOB_ROOT / job_id
        directory.mkdir(mode=0o700)
        source = directory / filename
        output = directory / f"{Path(filename).stem}_with_prefix.xlsx"
        source.write_bytes(data)
        source.chmod(0o600)
        summary: ProcessSummary = process_workbook(source, output)
        summary_path = directory / "summary.json"
        summary_path.write_text(json.dumps(summary.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
        output.chmod(0o600)
        return {"ok": True, "jobId": job_id, "summary": summary.to_dict(),
                "downloadUrl": f"/api/download/{job_id}"}
    except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as exc:
        if directory is not None:
            shutil.rmtree(directory, ignore_errors=True)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        if directory is not None:
            shutil.rmtree(directory, ignore_errors=True)
        raise HTTPException(status_code=500, detail=f"处理失败：{type(exc).__name__}") from exc


@app.get("/api/download/{job_id}")
def download(job_id: str) -> FileResponse:
    directory = _job_dir(job_id)
    summaries = list(directory.glob("*_with_prefix.xlsx"))
    if not summaries:
        raise HTTPException(status_code=404, detail="处理结果不存在或已过期")
    output = summaries[0]
    return FileResponse(output, filename=output.name,
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/api/job/{job_id}")
def job_status(job_id: str) -> dict[str, Any]:
    directory = _job_dir(job_id)
    summary = directory / "summary.json"
    if not summary.exists():
        raise HTTPException(status_code=404, detail="任务结果不存在")
    return _read_summary(summary)


if __name__ == "__main__":
    import os
    import uvicorn
    uvicorn.run(app, host=os.environ.get("RECON_HOST", "127.0.0.1"),
                port=int(os.environ.get("RECON_PORT", "8091")), log_level="warning")
