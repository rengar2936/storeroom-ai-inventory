# Deployment and Maintenance Guide

This document describes the generic deployment and maintenance process for the Storeroom AI Inventory Assistant. It is safe for a public repository and does not include private IP addresses, credentials, production database content, Webhook keys, or Dify API keys.

## Architecture

```text
WeCom / Chat client
  -> LangBot or another bot adapter
    -> Dify workflow
      -> Storeroom Inventory API
        -> SQLite inventory database
        -> Excel import/export
        -> Backups
        -> Optional WeCom notification webhook
```

Main responsibilities:

| Layer | Responsibility |
| --- | --- |
| Chat entry | User sends natural language query or inventory change request |
| Bot adapter | Receives messages and calls the Dify workflow |
| Dify workflow | Parses intent, normalizes JSON, routes query/preview/commit/admin actions |
| Inventory API | Enforces business rules, reads/writes SQLite, exports Excel, sends notifications |
| SQLite | Stores assets, logs, pending operations, aliases, import events, notification logs |
| Admin page | Provides Excel import, Excel export, and backup restore |

## Project Layout

```text
storeroom-ai-inventory
├── app/
│   ├── inventory_api.py
│   └── init_db.py
├── dify/
│   └── beijing_storeroom_inventory_workflow.yml
├── docs/
│   └── deployment-maintenance.md
├── scripts/
│   └── docker-entrypoint.sh
├── Dockerfile
├── docker-compose.yml
├── .env.example
├── .gitignore
└── README.md
```

Runtime data is stored outside the image in `/data`:

```text
/data/storeroom.db
/data/backups
/data/exports
/data/uploads
/data/import_previews
/data/.admin_secret
```

## Docker Deployment

Copy the example environment file:

```bash
cp .env.example .env
```

Edit `.env`:

```bash
PUBLIC_BASE_URL=http://YOUR_SERVER_IP:8765
STOREROOM_ADMIN_USER=admin
STOREROOM_ADMIN_PASSWORD=CHANGE_ME_STRONG_PASSWORD
WECOM_ERP_WEBHOOK=
```

Start the service:

```bash
docker compose up -d --build
```

Check health:

```bash
curl -s http://127.0.0.1:8765/health
```

Stop:

```bash
docker compose down
```

View logs:

```bash
docker logs -f storeroom-api
```

## Configuration

| Variable | Description |
| --- | --- |
| `HOST_PORT` | Host port mapped to container port `8765` |
| `PUBLIC_BASE_URL` | Public URL used in admin and download links |
| `STOREROOM_ADMIN_USER` | Admin page username |
| `STOREROOM_ADMIN_PASSWORD` | Admin page password |
| `STOREROOM_DB_PATH` | SQLite database path inside container |
| `STOREROOM_BACKUP_DIR` | Backup directory |
| `STOREROOM_EXPORT_DIR` | Excel export directory |
| `STOREROOM_UPLOAD_DIR` | Upload directory |
| `STOREROOM_IMPORT_PREVIEW_DIR` | Import preview cache directory |
| `WECOM_ERP_WEBHOOK` | Optional WeCom group robot webhook |
| `WECOM_NOTIFY_DRY_RUN` | Set to `1` to log notifications without sending |
| `WECOM_NOTIFY_MAX_ROWS` | Max detail rows in notification message |

## Dify Workflow

The workflow DSL is located at:

```text
dify/beijing_storeroom_inventory_workflow.yml
```

The default API URL inside the DSL is:

```text
http://storeroom-api:8765
```

If Dify runs outside this Docker Compose network, replace the URL with an address reachable from Dify, for example:

```text
http://YOUR_SERVER_IP:8765
```

The workflow expects:

| Item | Value |
| --- | --- |
| Input variable | `langbot_user_message_text` |
| Output variable | `summary` |
| Response mode | `blocking` |

## Business Rules

- Serial number is the primary lookup key.
- If a request contains serial numbers, the API queries by serial number first.
- Query operations never write to the database.
- Change operations generate a preview first.
- The user must confirm before the database is updated.
- New inbound assets require serial number and location.
- Confirmed changes are logged in `operation_logs`.
- Confirmed changes create a database backup before writing.
- Optional WeCom notifications are sent after successful commit.

## Admin Page

Users can ask the assistant for:

```text
导入
导出
备份恢复
```

The API returns a 24-hour admin link:

```text
http://YOUR_SERVER_IP:8765/admin?token=...
```

The admin page supports:

- Excel import with preview.
- Excel export with inventory and operation log sheets.
- Backup restore.

## Excel Import

Recommended first-sheet headers:

```text
序列号
物料编码
物料名称
规格型号
供应商
批号
仓位
盘点结果
保管人
最后操作时间
备注
```

Rules:

- `序列号` is required.
- Rows without serial numbers are skipped and listed in preview.
- Duplicate serial numbers block import.
- New sheet is treated as the source of truth.
- Operation logs are retained for the configured retention period.
- A backup is created before import confirmation.

## Backups

Backups are stored in:

```text
/data/backups
```

Default policy:

- Backup before confirmed inventory changes.
- Backup before import confirmation.
- Backup before restore.
- Keep the latest 30 backups.

## Database Tables

| Table | Purpose |
| --- | --- |
| `assets` | Current inventory |
| `operation_logs` | Change history |
| `pending_operations` | Pending confirmations |
| `location_aliases` | Location aliases |
| `material_aliases` | Material aliases |
| `import_events` | Import and restore audit events |
| `notification_logs` | WeCom notification delivery logs |

## API Endpoints

| Endpoint | Method | Description |
| --- | --- | --- |
| `/health` | GET | Health check |
| `/query?format=text` | GET/POST | Inventory query |
| `/logs?format=text` | GET/POST | Operation log query |
| `/preview?format=text` | POST | Change preview |
| `/commit?format=text` | POST | Confirm change |
| `/export-xlsx` | GET | Export Excel |
| `/admin?token=...` | GET | Admin page |
| `/admin/import-preview?token=...` | POST | Import preview |
| `/admin/import-confirm?token=...` | POST | Confirm import |
| `/admin/backups?token=...` | GET | Backup list |
| `/admin/restore?token=...` | POST | Restore backup |

## Security Checklist

- Change `STOREROOM_ADMIN_PASSWORD` before production use.
- Do not commit `.env`.
- Do not commit `.db`, backup files, exported Excel files, uploaded files, logs, or admin secret files.
- Do not hard-code Webhook URLs or API keys.
- Enable secret scanning on public GitHub repositories.
- Review Dify workflow URLs before publishing.
