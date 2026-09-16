"""Taxtool 财务工具中心门户，默认只监听 127.0.0.1:8088。"""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import mimetypes
import os

ROOT = Path(__file__).resolve().parent
PORTAL = ROOT / "portal"
HOST = os.environ.get("PORTAL_HOST", "127.0.0.1")
PORT = int(os.environ.get("PORTAL_PORT", "8088"))

class Handler(BaseHTTPRequestHandler):
    server_version = "TaxtoolPortal/1.0"
    def log_message(self, fmt, *args):
        print("[portal] " + (fmt % args))
    def do_GET(self):
        path = self.path.split("?", 1)[0]
        rel = "index.html" if path in ("", "/") else path.lstrip("/")
        target = (PORTAL / rel).resolve()
        if PORTAL not in target.parents or not target.is_file():
            self.send_error(404)
            return
        data = target.read_bytes()
        content_type = mimetypes.guess_type(str(target))[0] or "application/octet-stream"
        self.send_response(200)
        self.send_header("Content-Type", content_type + ("; charset=utf-8" if target.suffix in {".html", ".css", ".js"} else ""))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

if __name__ == "__main__":
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"Taxtool portal: http://{HOST}:{PORT}/")
    server.serve_forever()
