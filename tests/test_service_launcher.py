import os
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch

import pytest

from scripts.service import LOCAL_HOST, SERVICES, main


@pytest.mark.parametrize(
    "name,port,entry",
    [
        ("portal", 8088, "portal_server.py"),
        ("card", 4173, "app_server.py"),
        ("tax", 8090, "webapp:app"),
        ("reconcile", 8091, "reconcile_tool.webapp:app"),
        ("match", 8092, "match_webapp:app"),
    ],
)
def test_service_contract(name, port, entry):
    service = SERVICES[name]
    command, overrides = service.invocation(port)
    assert port == service.port
    assert command[0] == sys.executable
    assert entry in command
    assert LOCAL_HOST in [*command, *overrides.values()]
    assert str(port) in [*command, *overrides.values()]


def test_portal_dry_run_does_not_run_or_expose_environment(capsys, monkeypatch):
    monkeypatch.setenv("FINANCE_PASSWORD", "test-secret-not-for-output")
    with patch("scripts.service.subprocess.run") as run:
        assert main(["run", "portal", "--port", "12345", "--dry-run"]) == 0
        run.assert_not_called()
    output = capsys.readouterr().out
    assert "PORTAL_HOST=127.0.0.1" in output
    assert "PORTAL_PORT=12345" in output
    assert "portal_server.py" in output
    assert "test-secret-not-for-output" not in output


def test_run_uses_repo_root_and_preserves_auth_setting(monkeypatch):
    root = Path(__file__).resolve().parents[1]
    monkeypatch.setenv("WEB_AUTH_REQUIRED", "1")
    monkeypatch.setenv("APP_HOST", "0.0.0.0")
    with patch("scripts.service.subprocess.run") as run:
        run.return_value.returncode = 4
        assert main(["run", "card"]) == 4
        args, kwargs = run.call_args
        assert args[0] == [sys.executable, "app_server.py"]
        assert kwargs["cwd"] == root
        assert kwargs["env"]["WEB_AUTH_REQUIRED"] == "1"
        assert kwargs["env"]["APP_HOST"] == LOCAL_HOST


def test_cli_lists_services_from_another_directory(tmp_path):
    launcher = Path(__file__).resolve().parents[1] / "scripts" / "service.py"
    result = subprocess.run(
        [sys.executable, str(launcher), "list"],
        cwd=tmp_path,
        env=os.environ,
        capture_output=True,
        text=True,
        check=True,
    )
    assert [line.split(":", 1)[0] for line in result.stdout.splitlines()] == list(SERVICES)


def test_run_rejects_out_of_range_port(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["run", "match", "--port", "65536"])
    assert exc.value.code == 2
    assert "65535" in capsys.readouterr().err
