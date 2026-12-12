#!/usr/bin/env python3
"""袋鼠报税 — 网页端（上传截图 → 自动出表 → 下载 Excel）

設計原則（和命令列/GUI/監聽器一致）:
- 识别与出表一律走 report_tax.process_folder(),网页层不碰任何业务逻辑
- 一次只跑一批(雲端 OCR 是慢活,併發會互相拖垮)
- 识别失败就明说原因，绝不出「半对」的表
- 上传的真实流水 7 天后自动删除；登录保护由 WEB_AUTH_REQUIRED 控制

啟動:
    python3 webapp.py                      # 本機 http://127.0.0.1:8090
    WEB_PORT=8090 WEB_HOST=0.0.0.0 python3 webapp.py
"""

import hashlib
import hmac
import os
import re
import shutil
import threading
import time
import uuid
import zipfile
from collections import OrderedDict
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

import report_tax as rt
from fastapi import FastAPI, Form, Request, UploadFile, File
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, PlainTextResponse, RedirectResponse

BASE = Path(__file__).resolve().parent
DATA = BASE / "webdata"
UPLOADS = DATA / "uploads"
RESULTS = DATA / "results"
USERS_FILE = BASE / "web_users.txt"
RETENTION_DAYS = int(os.environ.get("WEB_RETENTION_DAYS", "7"))
SESSION_HOURS = int(os.environ.get("WEB_SESSION_HOURS", "12"))
MAX_FILES = 40
MAX_BYTES_EACH = 8 * 1024 * 1024
IMAGE_EXTS = {".jpg", ".jpeg", ".png"}

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
_lock = threading.Lock()          # 一次只跑一批
_queue: "OrderedDict[str, dict]" = OrderedDict()
_jobs: dict[str, dict] = {}


def format_tax_output_name(date_text: str | None) -> str:
    """按交易日期生成财务人员容易识别的输出名，例如「袋鼠报税-9.13.xlsx」。"""
    match = re.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", date_text or "")
    if not match:
        return "袋鼠报税-未知日期.xlsx"
    return f"袋鼠报税-{int(match.group(2))}.{int(match.group(3))}.xlsx"


def _truthy(name: str) -> bool:
    """环境变量写 "0" 也是非空字符串,直接 bool() 会得到 True —— 必须显式解析。"""
    return os.environ.get(name, "").strip().lower() in ("1", "true", "yes", "on")


def _auth_required() -> bool:
    """默认保留登录；只有显式 WEB_AUTH_REQUIRED=0 才进入免登录模式。"""
    return os.environ.get("WEB_AUTH_REQUIRED", "1").strip().lower() not in (
        "0", "false", "no", "off"
    )


def _users() -> dict:
    """web_users.txt 每行 user:password(此檔已 gitignore,絕不入库)。"""
    if not USERS_FILE.exists():
        return {}
    out = {}
    for line in USERS_FILE.read_text(encoding="utf-8", errors="ignore").splitlines():
        if ":" in line and not line.strip().startswith("#"):
            name, _, pwd = line.partition(":")
            out[name.strip()] = pwd.strip()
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
    cookie = request.cookies.get("tax_session", "")
    parts = cookie.split("|")
    if len(parts) != 3:
        return None
    user, expire, sig = parts
    if not expire.isdigit() or int(expire) < time.time():
        return None
    if not hmac.compare_digest(_sign(f"{user}|{expire}"), sig):
        return None
    return user if user in _users() else None


LOGIN_PAGE = """<h1>袋鼠报税</h1><div class="muted">请登录后上传文件</div>
<form method="post" action="/login" style="margin-top:18px">
<input name="user" placeholder="账号" style="width:100%;padding:9px;margin:6px 0;border:1px solid #DFE4EA;border-radius:7px">
<input name="password" type="password" placeholder="密码" style="width:100%;padding:9px;margin:6px 0;border:1px solid #DFE4EA;border-radius:7px">
<button type="submit">登录</button></form>"""


STATIC = BASE / "static"

def _html(body: str) -> HTMLResponse:
    page = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>袋鼠报税-V1.0.1</title>
<style>body{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;background:#F3F6FA;color:#182230;margin:0;padding:24px}.card{max-width:760px;margin:0 auto;background:#fff;border:1px solid #DFE4EA;border-radius:10px;padding:22px 24px}h1{font-size:19px;margin:0 0 4px}.muted{color:#667085;font-size:13px}input[type=file]{margin:14px 0;width:100%}button{background:#2563EB;color:#fff;border:0;border-radius:7px;padding:10px 16px;font-size:14px;cursor:pointer}a{color:#2563EB}</style></head><body><div class="card">{body}</div></body></html>"""
    return HTMLResponse(page.replace("{body}", body))



def _safe_name(name: str) -> str:
    """上傳檔名可能帶路徑或 ../,一律剝成純檔名,防目錄穿越。"""
    return re.sub(r"[\x00-\x1f]", "", Path(name or "file").name)[:120] or "file"


# ---------------- 頁面 ----------------
@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    user = _current_user(request)
    if not user:
        return _html(LOGIN_PAGE)
    template = (STATIC / "index.html").read_text(encoding="utf-8")
    if _auth_required():
        identity = f"已登录：{user}　|　<a href='/logout'>退出登录</a>"
    else:
        identity = ""
    return HTMLResponse(template.replace("<!--AUTH_STATUS-->", identity))


@app.get("/sample.png")
def sample():
    return FileResponse(STATIC / "sample.png")


@app.get("/styles.css")
def styles():
    return FileResponse(STATIC / "styles.css", media_type="text/css")


@app.get("/app.js")
def script():
    return FileResponse(STATIC / "app.js", media_type="text/javascript")


@app.post("/login")
def login(user: str = Form(default=""), password: str = Form(default="")):
    if not _auth_required():
        return RedirectResponse("/", status_code=303)
    users = _users()
    if not users:
        return _html("<h1>尚未设置账号</h1><div class='muted'>请在程序目录创建 "
                     "web_users.txt，内容一行一个 <code>账号:密码</code>，重启服务。</div>")
    if user in users and hmac.compare_digest(users[user], password):
        resp = RedirectResponse("/", status_code=303)
        resp.set_cookie("tax_session", _make_cookie(user), max_age=SESSION_HOURS * 3600,
                        httponly=True, samesite="lax", secure=_truthy("WEB_SECURE_COOKIE"))
        return resp
    time.sleep(0.6)                      # 減緩暴力猜密碼
    return _html("<h1>登录失败</h1><div class='muted'>账号或密码不对。</div>" + LOGIN_PAGE)


@app.get("/logout")
def logout():
    resp = RedirectResponse("/", status_code=303)
    resp.delete_cookie("tax_session")
    return resp


@app.post("/upload")
async def upload(request: Request, files: list[UploadFile] = File(...)):
    user = _current_user(request)
    if not user:
        return JSONResponse({"error": "未登录"}, status_code=401)
    batch = datetime.now().strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]
    workdir, outdir = UPLOADS / batch, RESULTS / batch
    workdir.mkdir(parents=True, exist_ok=True)
    outdir.mkdir(parents=True, exist_ok=True)

    count = 0
    for f in files[:MAX_FILES]:
        raw = await f.read()
        name = _safe_name(f.filename)
        suffix = Path(name).suffix.lower()
        if len(raw) > MAX_BYTES_EACH:
            continue
        if suffix == ".zip":                     # 上传整个文件夹(压缩)
            tmp = workdir / name
            tmp.write_bytes(raw)
            try:
                with zipfile.ZipFile(tmp) as zf:
                    for member in zf.namelist():
                        target = Path(_safe_name(member))
                        if target.suffix.lower() in IMAGE_EXTS and not member.endswith("/"):
                            (workdir / target.name).write_bytes(zf.read(member))
                            count += 1
            except zipfile.BadZipFile:
                pass
            tmp.unlink(missing_ok=True)
        elif suffix in IMAGE_EXTS:
            (workdir / name).write_bytes(raw)
            count += 1
    if count == 0:
        shutil.rmtree(workdir, ignore_errors=True)
        shutil.rmtree(outdir, ignore_errors=True)
        return JSONResponse({"error": "没有收到可用的图片"}, status_code=400)

    with _lock:
        _jobs[batch] = {
            "status": "queued", "log": "排队中，前面还有任务…", "links": [], "summary": "",
            "progress": 0, "stage": "queued", "current": 0, "total": count,
            "elapsedSeconds": 0, "warningDetails": [],
        }
        _queue[batch] = {"workdir": workdir, "outdir": outdir, "user": user, "tool": "tax"}
    threading.Thread(target=_worker, daemon=True).start()
    return JSONResponse({"batch": batch})


def _worker() -> None:
    """一次只跑一批:雲端 OCR 是 CPU/網路慢活,併發只會互相拖垮。"""
    while True:
        with _lock:
            if not _queue:
                return
            batch, job = _queue.popitem(last=False)
            started_at = time.monotonic()
            _jobs[batch].update({"status": "running", "stage": "ocr", "progress": 5,
                                 "current": 0, "total": 0, "elapsedSeconds": 0,
                                 "log": "准备开始识别……"})

        def on_progress(event: dict) -> None:
            with _lock:
                item = _jobs.get(batch)
                if item is None:
                    return
                item.update({
                    "stage": event.get("stage", "running"),
                    "progress": event.get("percent", item.get("progress", 0)),
                    "current": event.get("current", item.get("current", 0)),
                    "total": event.get("total", item.get("total", 0)),
                    "log": event.get("message", item.get("log", "处理中……")),
                    "elapsedSeconds": int(time.monotonic() - started_at),
                })
        try:
            summary = rt.process_folder(job["workdir"], output=job["outdir"] / "batch.xlsx",
                                        verbose=False, progress=on_progress)
            # 跨日時 process_folder 會按日期各出一張;單日時就是傳給它的那個檔名。
            # 這些檔本來就在 outdir 裡,別再自我複製(會 SameFileError)。
            files = []
            for date_text, source, _amounts in summary.get("outputs") or []:
                source = Path(source)
                target = job["outdir"] / format_tax_output_name(date_text)
                if source.resolve() != target.resolve():
                    shutil.copy2(source, target)
                    source.unlink(missing_ok=True)
                files.append(target)
            if not files:
                files = sorted(job["outdir"].glob("*.xlsx"))
            names = []
            for src in files:
                if src.parent != job["outdir"]:
                    src = shutil.copy2(src, job["outdir"] / src.name)
                names.append(src.name)
            names = sorted(set(names))
            if names:
                _jobs[batch]["links"] = [f"/download/{batch}/{quote(n)}" for n in names]
                total = sum(summary.get("amounts") or [])
                warn = summary.get("warnings") or []
                _jobs[batch].update({
                    "summary": (
                    f"完成：{summary.get('entries', 0)} 笔 / 总额 {total:,}"
                    + (f"；有 {len(warn)} 条需人工核对" if warn else "；无异常提醒")),
                    "warningDetails": summary.get("warning_details") or [],
                    "status": "done", "stage": "done", "progress": 100,
                    "current": summary.get("images", 0), "total": summary.get("images", 0),
                    "elapsedSeconds": int(time.monotonic() - started_at),
                })
            else:
                _jobs[batch].update({"summary": f"这批没出表：{summary.get('note') or '未识别到交易'}",
                                     "status": "failed", "stage": "failed", "progress": 100,
                                     "elapsedSeconds": int(time.monotonic() - started_at)})
        except rt.OcrUnavailable as exc:
            # 寧可不出表,也不出一張半對的表 —— 原因原樣給使用者看
            _jobs[batch].update({"status": "failed", "stage": "failed", "progress": 100,
                                 "summary": f"识别失败：{exc}",
                                 "elapsedSeconds": int(time.monotonic() - started_at)})
        except Exception as exc:
            _jobs[batch].update({"status": "failed", "stage": "failed", "progress": 100,
                                 "summary": f"处理异常：{type(exc).__name__}: {exc}",
                                 "elapsedSeconds": int(time.monotonic() - started_at)})
        finally:
            _cleanup_old()


@app.get("/api/job/{batch}")
def job_status(batch: str, request: Request):
    if not _current_user(request):
        return JSONResponse({"error": "未登录"}, status_code=401)
    job = _jobs.get(batch)
    if not job:
        return JSONResponse({"status": "unknown", "log": "", "links": [], "summary": "任务不存在"})
    return JSONResponse({
        k: job.get(k) for k in (
            "status", "log", "links", "summary", "progress", "stage", "current",
            "total", "elapsedSeconds", "warningDetails"
        )
    })


@app.get("/download/{batch}/{filename}")
def download(batch: str, filename: str, request: Request):
    if not _current_user(request):
        return PlainTextResponse("未登录", status_code=401)
    if not re.fullmatch(r"[0-9a-fA-F\-]{6,40}", batch):        # 批次號格式校驗,防穿越
        return PlainTextResponse("bad batch", status_code=400)
    path = (RESULTS / batch / _safe_name(filename)).resolve()
    if not str(path).startswith(str(RESULTS.resolve())) or not path.is_file():
        return PlainTextResponse("not found", status_code=404)
    from fastapi.responses import FileResponse
    return FileResponse(path, filename=path.name,
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _cleanup_old() -> None:
    """真實流水不在伺服器久留:超過 RETENTION_DAYS 的批次連圖帶表刪掉。"""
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


if __name__ == "__main__":
    UPLOADS.mkdir(parents=True, exist_ok=True)
    RESULTS.mkdir(parents=True, exist_ok=True)
    _cleanup_old()
    if _auth_required() and not _users():
        print("[警告] web_users.txt 不存在，谁也登不进去。先建一行「账号:密码」再启动。")
    import uvicorn
    uvicorn.run(app, host=os.environ.get("WEB_HOST", "127.0.0.1"),
                port=int(os.environ.get("WEB_PORT", "8090")), log_level="warning")
