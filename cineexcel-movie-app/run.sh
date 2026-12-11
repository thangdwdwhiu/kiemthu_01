#!/usr/bin/env bash
# Chay app tren macOS / Linux / Git Bash.
set -e
cd "$(dirname "$0")"

PY=".venv/bin/python"
if [ ! -x "$PY" ]; then
    PY=".venv/Scripts/python.exe"
fi
if [ ! -x "$PY" ]; then
    echo "Chua co .venv. Chay truoc: python ../setup.py"
    exit 1
fi

exec "$PY" app.py
