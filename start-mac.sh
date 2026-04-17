#!/bin/bash
set -euo pipefail

ROOT="/Users/dongjia/Documents/WordAI-Addin"
WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
LOG_FILE="$ROOT/word-ai-addon.log"
PID_FILE="$ROOT/word-ai-addon.pid"

mkdir -p "$WEF_DIR"
cp "$ROOT/manifest.xml" "$WEF_DIR/WordAI.xml"

if lsof -ti tcp:3000 >/dev/null 2>&1; then
  echo "Word AI add-in server is already running on port 3000."
elif [ -f "$PID_FILE" ] && kill -0 "$(cat "$PID_FILE")" 2>/dev/null; then
  echo "Word AI add-in server is already running."
else
  nohup node "$ROOT/server.js" > "$LOG_FILE" 2>&1 &
  echo $! > "$PID_FILE"
  echo "Started Word AI add-in server."
fi

echo "Manifest copied to: $WEF_DIR/WordAI.xml"
echo "Open Word, then use Home > Add-ins to load Word AI."
