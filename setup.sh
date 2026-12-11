#!/usr/bin/env bash
# Wrapper cho bash / Git Bash / macOS / Linux.
#   ./setup.sh        hoac:      bash setup.sh
set -e
cd "$(dirname "$0")"

PY=python3
if ! command -v python3 >/dev/null 2>&1; then
    PY=python
fi
if ! command -v "$PY" >/dev/null 2>&1; then
    echo "LOI: chua co Python 3.10+. Tai https://www.python.org/downloads/"
    exit 1
fi

exec "$PY" setup.py
