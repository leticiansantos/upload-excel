#!/usr/bin/env bash
# Create backend/.venv (Python 3.11), install requirements, and install frontend deps.
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"
VENV="backend/.venv"

# Package index: PIP_INDEX_URL, else index-url from pip.conf (uv does not read pip.conf).
INDEX_URL="${PIP_INDEX_URL:-}"
if [[ -z "$INDEX_URL" ]]; then
  for conf in "$HOME/.config/pip/pip.conf" "$HOME/.pip/pip.conf" "$HOME/Library/Application Support/pip/pip.conf"; do
    if [[ -f "$conf" ]]; then
      INDEX_URL="$(sed -n 's/^[[:space:]]*index-url[[:space:]]*=[[:space:]]*//p' "$conf" | head -1)"
      [[ -n "$INDEX_URL" ]] && break
    fi
  done
fi

if command -v uv >/dev/null 2>&1; then
  [[ -x "$VENV/bin/python" ]] || uv venv --python 3.11 "$VENV"
  uv pip install --python "$VENV/bin/python" ${INDEX_URL:+--index-url "$INDEX_URL"} -r requirements.txt
else
  PY="$(command -v python3.11 || true)"
  [[ -n "$PY" ]] || { echo "ERROR: python3.11 not found (install it or uv)." >&2; exit 1; }
  [[ -x "$VENV/bin/python" ]] || "$PY" -m venv "$VENV"
  "$VENV/bin/python" -m pip install ${INDEX_URL:+--index-url "$INDEX_URL"} -r requirements.txt
fi

if [[ -f frontend/package.json ]]; then
  (cd frontend && npm ci)
else
  echo "WARNING: frontend/package.json not found; skipping npm ci." >&2
fi
echo "Done. Run scripts/dev.sh to start the backend on port ${PORT:-8006}."
