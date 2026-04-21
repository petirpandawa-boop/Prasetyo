#!/bin/sh
set -eu

echo "[start] app preflight started"
echo "[start] uid=$(id -u) gid=$(id -g)"

for d in /app/logs /app/private_uploads /app/backups; do
  if [ -d "$d" ]; then
    if [ -w "$d" ]; then
      echo "[start] writable: $d"
    else
      echo "[start] NOT writable: $d"
    fi
  else
    echo "[start] missing dir: $d"
  fi
done

python3 - <<'PY'
import os
import socket
import sys
import time
from urllib.parse import urlparse


def wait_socket(host, port, name, timeout=60):
    deadline = time.time() + timeout
    last_error = None
    while time.time() < deadline:
        try:
            with socket.create_connection((host, port), 2):
                print(f"[start] {name} reachable at {host}:{port}")
                return
        except OSError as exc:
            last_error = exc
            time.sleep(1)
    raise RuntimeError(f"{name} not reachable at {host}:{port}: {last_error}")


db_url = os.environ.get("DATABASE_URL", "")
if db_url:
    parsed = urlparse(db_url)
    db_host = parsed.hostname or "db"
    db_port = parsed.port or 5432
    wait_socket(db_host, db_port, "database", timeout=90)

rate_limit_uri = os.environ.get("RATELIMIT_STORAGE_URI", "")
if rate_limit_uri.startswith("redis://"):
    parsed = urlparse(rate_limit_uri)
    redis_host = parsed.hostname or "redis"
    redis_port = parsed.port or 6379
    wait_socket(redis_host, redis_port, "redis", timeout=60)

print("[start] dependency preflight done")
PY

exec gunicorn \
  --bind 0.0.0.0:5000 \
  --workers "${GUNICORN_WORKERS:-1}" \
  --threads "${GUNICORN_THREADS:-4}" \
  --timeout "${GUNICORN_TIMEOUT:-120}" \
  --access-logfile - \
  --error-logfile - \
  wsgi:app
