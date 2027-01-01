#!/bin/bash
cd "$(dirname "$0")"
PY="/Users/xin/.workbuddy/binaries/python/envs/default/bin/python"
[ -x "$PY" ] || PY="$(command -v python3)"
exec "$PY" app.py
