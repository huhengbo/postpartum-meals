#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
python3 build.py
git add -A
if git diff --cached --quiet; then
  echo "没有检测到改动，无需发布。"
  exit 0
fi
git commit -m "update: 更新月子餐食谱 $(date '+%Y-%m-%d %H:%M')"
git push
echo "已推送，约 15-30 秒后生效：https://huhengbo.github.io/postpartum-meals/"
