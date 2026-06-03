FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    STOREROOM_DB_PATH=/data/storeroom.db \
    STOREROOM_BACKUP_DIR=/data/backups \
    STOREROOM_EXPORT_DIR=/data/exports \
    STOREROOM_UPLOAD_DIR=/data/uploads \
    STOREROOM_IMPORT_PREVIEW_DIR=/data/import_previews \
    STOREROOM_ADMIN_SECRET_FILE=/data/.admin_secret

WORKDIR /app

COPY app/ /app/
COPY scripts/docker-entrypoint.sh /usr/local/bin/docker-entrypoint.sh

RUN chmod +x /usr/local/bin/docker-entrypoint.sh

EXPOSE 8765

ENTRYPOINT ["docker-entrypoint.sh"]
