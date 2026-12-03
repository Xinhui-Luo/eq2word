#!/usr/bin/env bash
cd "$(dirname "$0")"
python3 "./scripts/auto_setup.py" "$@"
rc=$?
echo ""
if [ $rc -ne 0 ]; then
  echo "[!] 安装脚本退出码：$rc（请查看上方日志）"
fi
read -rp "按回车键关闭窗口..." _
exit $rc
