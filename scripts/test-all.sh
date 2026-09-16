#!/usr/bin/env bash
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT"
export PYTHONDONTWRITEBYTECODE=1
python3 -m pytest -p no:cacheprovider tests/ -q
PYTHONPYCACHEPREFIX="${TMPDIR:-/tmp}/taxtool-unified-compile-cache" \
python3 -m compileall -q \
  card_audit_sync reconcile_tool \
  app_server.py portal_server.py webapp.py match_webapp.py report_tax.py \
  gui.py watch_folder.py generate_spec.py
