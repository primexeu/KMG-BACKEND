#!/bin/sh
set -e

APP_MODE="${APP_SERVER:-api}"
PORT="${PORT:-5000}"

echo "[entrypoint] APP_SERVER=${APP_MODE}, PORT=${PORT}"

if [ "$APP_MODE" = "streamlit" ]; then
  echo "[entrypoint] starting Streamlit UI"
  exec streamlit run app.py --server.address 0.0.0.0 --server.port "${PORT}"
else
  echo "[entrypoint] starting Flask API"
  exec python start_api.py
fi
