#!/bin/sh
set -e

cd "$(dirname "$0")"

if [ ! -d ".venv" ]; then
  python3 -m venv .venv
fi

. .venv/bin/activate
python -m pip install -r requirements.txt
if command -v xdg-open >/dev/null 2>&1; then
  xdg-open "http://127.0.0.1:8050" >/dev/null 2>&1 || true
fi
python app.py
