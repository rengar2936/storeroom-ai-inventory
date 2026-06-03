- Chat-based inventory query and stock update workflow
- Serial-number-first matching for reliable asset lookup
- Preview-before-commit safety model
- Excel import/export with backup and restore
- Optional WeCom notification after confirmed changes
- One-command Docker deployment

# Storeroom AI Inventory Assistant

一个面向库房库存管理的 AI 助手后端示例，支持自然语言库存查询、出入库预览、确认写入、Excel 导入导出、备份恢复和企业微信变更通知。

本仓库是脱敏后的通用部署包，不包含真实库存数据库、Webhook、内网 IP、Dify API Key、日志或备份文件。

## Features

- 序列号唯一键优先查询。
- 支持多序列号批量查询。
- 出库、入库、调拨、新增入库先预览，确认后写库。
- 新增入库必须提供序列号和位置。
- SQLite 持久化库存和流水。
- Excel 导入、导出，多 sheet 导出库存和流水。
- 管理页面支持导入、导出、备份恢复。
- 每次确认写入、导入、恢复前自动备份。
- 保留最近 30 个备份。
- 流水保留最近 1 年。
- 确认写入成功后可推送企业微信群机器人通知。
- 提供 Dify 工作流 DSL 示例。
- Docker Compose 快捷部署。

## Quick Start

```bash
cp .env.example .env
```

编辑 `.env`：

```bash
PUBLIC_BASE_URL=http://YOUR_SERVER_IP:8765
STOREROOM_ADMIN_PASSWORD=CHANGE_ME_STRONG_PASSWORD
WECOM_ERP_WEBHOOK=
```

启动：

```bash
docker compose up -d --build
```

健康检查：

```bash
curl -s http://127.0.0.1:8765/health
```

打开管理页面：

```bash
curl -s "http://127.0.0.1:8765/query?operation=导入导出管理&raw_text=导入&format=text"
```

或通过 Dify/LangBot/企业微信发送：

```text
导入
导出当前Excel表格
备份恢复
```

## Data

Docker 使用命名卷 `storeroom_data` 保存数据：

```text
/data/storeroom.db
/data/backups
/data/exports
/data/uploads
/data/import_previews
```

首次启动时会自动初始化空数据库和少量示例别名。

## API

| Endpoint | Method | Description |
| --- | --- | --- |
| `/health` | GET | 健康检查 |
| `/query?format=text` | POST/GET | 查询库存 |
| `/logs?format=text` | POST/GET | 查询流水 |
| `/preview?format=text` | POST | 变更预览 |
| `/commit?format=text` | POST | 确认写入 |
| `/export-xlsx` | GET | 导出 Excel |
| `/admin?token=...` | GET | 管理页面 |

## Dify

示例 DSL：

```text
dify/beijing_storeroom_inventory_workflow.yml
```

默认 API 地址为：

```text
http://storeroom-api:8765
```

如果 Dify 不在同一个 Docker 网络，请将 DSL 中的 API URL 改成实际可访问地址。

## Configuration

`.env` 常用配置：

| Variable | Description |
| --- | --- |
| `PUBLIC_BASE_URL` | 管理链接和下载链接中展示的外部访问地址 |
| `STOREROOM_ADMIN_USER` | 管理页面账号 |
| `STOREROOM_ADMIN_PASSWORD` | 管理页面密码 |
| `WECOM_ERP_WEBHOOK` | 企业微信群机器人 Webhook，留空则不推送 |
| `WECOM_NOTIFY_DRY_RUN` | `1` 表示只记录不发送 |
| `WECOM_NOTIFY_MAX_ROWS` | 企业微信通知最多展示的变更明细条数 |

## Security

- 不要提交 `.env`。
- 不要提交真实数据库、备份、导出文件、上传文件和日志。
- 生产环境必须修改默认管理密码。
- 企业微信 Webhook 不应写入代码或文档。
- GitHub 公开仓库建议启用 secret scanning。

## Docs

更多说明见：

```text
docs/deployment-maintenance.md
```
