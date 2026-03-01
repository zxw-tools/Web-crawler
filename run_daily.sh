#!/usr/bin/env bash
set -euo pipefail

PROJECT_DIR="/Users/clawbot/Projects/网页爬虫"
LOG_DIR="$PROJECT_DIR/logs"
OUT_DIR="$PROJECT_DIR/outputs"

mkdir -p "$LOG_DIR" "$OUT_DIR"
cd "$PROJECT_DIR"

if [[ ! -d .venv ]]; then
  python3 -m venv .venv
fi

source .venv/bin/activate
pip install -r requirements.txt >/dev/null 2>&1 || true

# 始终更新同一个结果文件，不生成历史快照。
python agent/main.py --output outputs >> "$LOG_DIR/daily.log" 2>&1
