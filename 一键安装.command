#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
python3 "./scripts/auto_setup.py" "$@"
echo ""
read -rp "按回车键关闭窗口..." _
