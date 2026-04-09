#!/bin/zsh

cd "/Users/ADMIN/Documents/New project" || exit 1
python3 "/Users/ADMIN/Documents/New project/scripts/sync_excel.py"

echo ""
echo "同步完成，按任意键关闭窗口..."
read -n 1
