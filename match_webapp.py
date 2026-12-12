#!/usr/bin/env python3
"""匹配代理汇率独立网页服务。

只负责网页、附件临时保存和任务状态；实际匹配仍调用 tools/match_rate.py。
与袋鼠报税共用页面视觉基础，但使用独立端口和独立任务目录。
"""
from __future__ import annotations

import hashlib
import hmac
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import uuid
from collections import OrderedDict
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, PlainTextResponse, RedirectResponse

BASE = Path(__file__).resolve().parent
DATA = Path(os.environ.get("MATCH_DATA", str(BASE / "webdata_match"))).expanduser().resolve()
UPLOADS = DATA / "uploads"
RESULTS = DATA / "results"
STATIC = BASE / "match_static"
SHARED_STATIC = BASE / "static"
USERS_FILE = BASE / "web_users.txt"
RETENTION_DAYS = int(os.environ.get("WEB_RETENTION_DAYS", "7"))
SESSION_HOURS = int(os.environ.get("WEB_SESSION_HOURS", "12"))
MAX_BYTES_EACH = 8 * 1024 * 1024
SCRIPTS = BASE / "tools"
APP_VERSION = "V1.0.1"

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None, title="匹配代理汇率")
_lock = threading.Lock()
_queue: "OrderedDict[str, dict]" = OrderedDict()
_jobs: dict[str, dict] = {}


def _auth_required() -> bool:
    return os.environ.get("WEB_AUTH_REQUIRED", "1").strip().lower() not in (
        "0", "false", "no", "off"
    )


def _users() -> dict[str, str]:
    if not USERS_FILE.exists():
        return {}
    out: dict[str, str] = {}
    for line in USERS_FILE.read_text(encoding="utf-8", errors="ignore").splitlines():
        if ":" in line and not line.strip().startswith("#"):
            name, _, password = line.partition(":")
            out[name.strip()] = password.strip()
    return out


def _sign(token: str) -> str:
    secret = os.environ.get("WEB_SECRET", "dev-secret-change-me").encode()
    return hmac.new(secret, token.encode(), hashlib.sha256).hexdigest()[:32]


def _make_cookie(user: str) -> str:
    expire = int(time.time()) + SESSION_HOURS * 3600
    token = f"{user}|{expire}"
    return f"{token}|{_sign(token)}"


def _current_user(request: Request) -> str | None:
    if not _auth_required():
        return "public"
    parts = request.cookies.get("tax_session", "").split("|")
    if len(parts) != 3:
        return None
    user, expire, signature = parts
    if not expire.isdigit() or int(expire) < time.time():
        return None
    if not hmac.compare_digest(_sign(f"{user}|{expire}"), signature):
        return None
    return user if user in _users() else None


LOGIN_PAGE = """<h1>匹配代理汇率</h1><div class=\"muted\">请登录后上传文件</div>
<form method=\"post\" action=\"/login\" style=\"margin-top:18px\">
<input name=\"user\" placeholder=\"账号\" style=\"width:100%;padding:9px;margin:6px 0\">
<input name=\"password\" type=\"password\" placeholder=\"密码\" style=\"width:100%;padding:9px;margin:6px 0\">
<button type=\"submit\">登录</button></form>"""


def _html(body: str) -> HTMLResponse:
    return HTMLResponse(
        "<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
        "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">"
        "<title>匹配代理汇率-V1.0.1</title>"
        "<style>body{font-family:-apple-system,\"PingFang SC\",\"Microsoft YaHei\",sans-serif;"
        "background:#F3F6FA;color:#182230;margin:0;padding:24px}.card{max-width:760px;"
        "margin:0 auto;background:#fff;border:1px solid #DFE4EA;border-radius:10px;padding:22px 24px}"
        "button{background:#2563EB;color:#fff;border:0;border-radius:7px;padding:10px 16px}"
        ".muted{color:#667085;font-size:13px}</style></head><body><div class=\"card\">"
        + body
        + "</div></body></html>"
    )


def _safe_name(name: str | None) -> str:
    return re.sub(r"[\x00-\x1f]", "", Path(name or "file").name)[:120] or "file"


def _cleanup_old() -> None:
    deadline = time.time() - RETENTION_DAYS * 86400
    for root in (UPLOADS, RESULTS):
        if not root.exists():
            continue
        for item in root.iterdir():
            try:
                if item.stat().st_mtime < deadline:
                    shutil.rmtree(item, ignore_errors=True)
            except OSError:
                pass


@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    user = _current_user(request)
    if not user:
        return _html(LOGIN_PAGE)
    template = (STATIC / "index.html").read_text(encoding="utf-8")
    identity = (
        f"已登录：{user}　|　<a href='/logout'>退出登录</a>"
        if _auth_required()
        else ""
    )
    return HTMLResponse(template.replace("<!--AUTH_STATUS-->", identity))


@app.get("/sample-account.xlsx")
def sample_account():
    return FileResponse(STATIC / "sample-account.xlsx")


@app.get("/sample-bill.xlsx")
def sample_bill():
    return FileResponse(STATIC / "sample-bill.xlsx")


@app.get("/styles.css")
def styles():
    return FileResponse(SHARED_STATIC / "styles.css", media_type="text/css")


@app.get("/app.js")
def script():
    return FileResponse(STATIC / "app.js", media_type="text/javascript")


@app.get("/api/health")
def health():
    return {"ok": True, "tool": "match", "version": APP_VERSION}


@app.post("/login")
def login(user: str = Form(default=""), password: str = Form(default="")):
    if not _auth_required():
        return RedirectResponse("/", status_code=303)
    users = _users()
    if user in users and hmac.compare_digest(users[user], password):
        response = RedirectResponse("/", status_code=303)
        response.set_cookie(
            "tax_session",
            _make_cookie(user),
            max_age=SESSION_HOURS * 3600,
            httponly=True,
            samesite="lax",
            secure=os.environ.get("WEB_SECURE_COOKIE", "").strip().lower() in ("1", "true", "yes", "on"),
        )
        return response
    time.sleep(0.6)
    return _html("<h1>登录失败</h1><div class='muted'>账号或密码不对。</div>" + LOGIN_PAGE)


@app.get("/logout")
def logout():
    response = RedirectResponse("/", status_code=303)
    response.delete_cookie("tax_session")
    return response


@app.post("/upload_match")
async def upload_match(request: Request, xbox: UploadFile = File(...), bill: UploadFile = File(...)):
    user = _current_user(request)
    if not user:
        return JSONResponse({"error": "未登录"}, status_code=401)
    batch = datetime_batch()
    workdir, outdir = UPLOADS / batch, RESULTS / batch
    workdir.mkdir(parents=True, exist_ok=True)
    outdir.mkdir(parents=True, exist_ok=True)
    try:
        saved: dict[str, Path] = {}
        for key, upload in (("xbox", xbox), ("bill", bill)):
            raw = await upload.read(MAX_BYTES_EACH + 1)
            name = _safe_name(upload.filename)
            if not name.lower().endswith(".xlsx") or not raw or len(raw) > MAX_BYTES_EACH:
                raise ValueError(f"{key} 必须是 8MB 以内的 .xlsx")
            saved[key] = workdir / f"{key}.xlsx"
            saved[key].write_bytes(raw)
    except ValueError as exc:
        shutil.rmtree(workdir, ignore_errors=True)
        shutil.rmtree(outdir, ignore_errors=True)
        return JSONResponse({"error": str(exc)}, status_code=400)

    with _lock:
        _jobs[batch] = {"status": "queued", "log": "排队中…", "links": [], "summary": ""}
        _queue[batch] = {"workdir": workdir, "outdir": outdir, "user": user,
                         "xbox": saved["xbox"], "bill": saved["bill"]}
    threading.Thread(target=_worker, daemon=True).start()
    return JSONResponse({"batch": batch})


def datetime_batch() -> str:
    return time.strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]


def _run_match(batch_dir: Path, xbox: Path, bill: Path) -> tuple[bool, str]:
    command = [sys.executable, str(SCRIPTS / "match_rate.py"), str(xbox), str(bill)]
    try:
        process = subprocess.run(
            command,
            cwd=batch_dir,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=900,
        )
    except Exception as exc:
        return False, f"{type(exc).__name__}: {exc}"
    output = ((process.stdout or "") + "\n" + (process.stderr or "")).strip()
    return process.returncode == 0, output[-1500:]


def _worker() -> None:
    while True:
        with _lock:
            if not _queue:
                return
            batch, job = _queue.popitem(last=False)
            _jobs[batch]["status"] = "running"
            _jobs[batch]["log"] = "匹配中，请稍候……"
        try:
            ok, tail = _run_match(job["workdir"], job["xbox"], job["bill"])
            made = sorted(job["workdir"].glob("已完成*.xlsx"))
            if ok and made:
                for source in made:
                    shutil.copy2(source, job["outdir"] / source.name)
                _jobs[batch]["links"] = [f"/download/{batch}/{quote(item.name)}" for item in made]
                _jobs[batch]["summary"] = f"完成：生成 {len(made)} 个匹配结果文件"
                _jobs[batch]["status"] = "done"
            else:
                _jobs[batch]["status"] = "failed"
                _jobs[batch]["summary"] = f"匹配失败：{tail[-300:]}"
        except Exception as exc:
            _jobs[batch]["status"] = "failed"
            _jobs[batch]["summary"] = f"处理异常：{type(exc).__name__}: {exc}"
        finally:
            _cleanup_old()


@app.get("/api/job/{batch}")
def job_status(batch: str, request: Request):
    if not _current_user(request):
        return JSONResponse({"error": "未登录"}, status_code=401)
    job = _jobs.get(batch)
    if not job:
        return JSONResponse({"status": "unknown", "log": "", "links": [], "summary": "任务不存在"})
    return JSONResponse({key: job[key] for key in ("status", "log", "links", "summary")})


@app.get("/download/{batch}/{filename}")
def download(batch: str, filename: str, request: Request):
    if not _current_user(request):
        return PlainTextResponse("未登录", status_code=401)
    if not re.fullmatch(r"[0-9a-fA-F\-]{6,40}", batch):
        return PlainTextResponse("bad batch", status_code=400)
    path = (RESULTS / batch / _safe_name(filename)).resolve()
    try:
        path.relative_to(RESULTS.resolve())
    except ValueError:
        return PlainTextResponse("not found", status_code=404)
    if not path.is_file():
        return PlainTextResponse("not found", status_code=404)
    return FileResponse(path, filename=path.name,
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    UPLOADS.mkdir(parents=True, exist_ok=True)
    RESULTS.mkdir(parents=True, exist_ok=True)
    _cleanup_old()
    import uvicorn
    uvicorn.run(app, host=os.environ.get("WEB_HOST", "127.0.0.1"),
                port=int(os.environ.get("WEB_PORT", "8092")), log_level="warning")
