#!/bin/sh
set -eu

PORT="${PORT:-8000}"

exec uvicorn web.main:app \
  --host 0.0.0.0 \
  --port "$PORT" \
  --workers 1 \
  --log-level info \
  --timeout-keep-alive 75
