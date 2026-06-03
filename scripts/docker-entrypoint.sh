#!/usr/bin/env sh
set -eu

mkdir -p /data /data/backups /data/exports /data/uploads /data/import_previews

if [ ! -f "${STOREROOM_DB_PATH:-/data/storeroom.db}" ]; then
  python /app/init_db.py
else
  python /app/init_db.py >/dev/null
fi

exec python /app/inventory_api.py --host 0.0.0.0 --port "${PORT:-8765}"
