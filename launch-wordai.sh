#!/bin/zsh
set -euo pipefail

ROOT="/Users/dongjia/Documents/WordAI-Addin"
LOG_FILE="$ROOT/word-ai-launchd.log"

mkdir -p "$ROOT"
cd "$ROOT"

export WORDAI_PROVIDER="${WORDAI_PROVIDER:-ollama}"
export WORDAI_PORT="${WORDAI_PORT:-3000}"

exec /usr/bin/env node "$ROOT/server.js" >>"$LOG_FILE" 2>&1
