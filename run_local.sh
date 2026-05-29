#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [ "$1" = "web" ]; then
  python3 app.py
else
  python3 accounting_app.py
fi
