#!/usr/bin/env python3
"""Single, local-only entry point for the independently runnable Taxtool services."""

from __future__ import annotations

import argparse
import os
import shlex
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LOCAL_HOST = "127.0.0.1"


@dataclass(frozen=True)
class Service:
    label: str
    port: int
    entry: str
    host_env: str | None = None
    port_env: str | None = None

    def invocation(self, port: int) -> tuple[list[str], dict[str, str]]:
        if self.host_env and self.port_env:
            return (
                [sys.executable, self.entry],
                {self.host_env: LOCAL_HOST, self.port_env: str(port)},
            )
        return (
            [
                sys.executable, "-m", "uvicorn", self.entry,
                "--host", LOCAL_HOST, "--port", str(port),
            ],
            {},
        )


SERVICES = {
    "portal": Service("财务工具主页", 8088, "portal_server.py", "PORTAL_HOST", "PORTAL_PORT"),
    "card": Service("收卡记录同步助手", 4173, "app_server.py", "APP_HOST", "APP_PORT"),
    "tax": Service("袋鼠报税", 8090, "webapp:app"),
    "reconcile": Service("对账处理", 8091, "reconcile_tool.webapp:app"),
    "match": Service("匹配代理汇率", 8092, "match_webapp:app"),
}


def local_port(value: str) -> int:
    try:
        port = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("端口必须是整数") from exc
    if not 1 <= port <= 65535:
        raise argparse.ArgumentTypeError("端口必须在 1 到 65535 之间")
    return port


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="列出或启动一个本机 Taxtool 服务")
    subcommands = parser.add_subparsers(dest="action", required=True)
    subcommands.add_parser("list", help="列出服务、默认端口和入口")
    run = subcommands.add_parser("run", help="仅启动指定的一个服务，不会部署")
    run.add_argument("service", choices=SERVICES)
    run.add_argument("--port", type=local_port, help="覆盖本次运行的本机端口")
    run.add_argument("--dry-run", action="store_true", help="预览，不启动服务")
    args = parser.parse_args(argv)

    if args.action == "list":
        for key, service in SERVICES.items():
            print(f"{key}: {service.label} http://{LOCAL_HOST}:{service.port}/ ({service.entry})")
        return 0

    service = SERVICES[args.service]
    command, overrides = service.invocation(args.port if args.port is not None else service.port)
    if args.dry_run:
        print(shlex.join([*(f"{key}={value}" for key, value in overrides.items()), *command]))
        return 0
    try:
        return subprocess.run(command, cwd=ROOT, env={**os.environ, **overrides}, check=False).returncode
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
