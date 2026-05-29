#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

python3 -m pip install --upgrade pip
python3 -m pip install -r requirements.txt
python3 -m unittest discover -s tests

echo "=================================================="
echo "تم تثبيت النظام بنجاح."
echo "لتشغيل النسخة الويب: python3 app.py"
echo "لتشغيل الواجهة المحاسبية: python3 accounting_app.py"
echo "=================================================="
