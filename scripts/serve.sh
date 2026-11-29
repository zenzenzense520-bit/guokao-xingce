#!/usr/bin/env bash
# 本地预览：启动静态服务器并输出访问地址（也可直接双击 web/index.html 使用）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
mkdir -p "$ROOT/logs"
PORT=8630
printf 'Serving %s at http://127.0.0.1:%s/web/index.html\n' "$ROOT" "$PORT"
python -m http.server "$PORT" --bind 127.0.0.1 --directory "$ROOT" >> "$ROOT/logs/serve.log" 2>&1
