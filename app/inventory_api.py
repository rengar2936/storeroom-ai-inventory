#!/usr/bin/env python3
from __future__ import annotations

import argparse
import base64
import cgi
import csv
import hashlib
import hmac
import html as html_lib
import json
import os
import posixpath
import re
import secrets
import shutil
import sqlite3
import time
import uuid
import zipfile
from datetime import datetime, timedelta
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse
from urllib.request import Request, urlopen
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape


APP_DIR = Path(__file__).resolve().parent


def load_env_file(path: Path) -> None:
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("'\"")
        if key and key not in os.environ:
            os.environ[key] = value


load_env_file(APP_DIR / ".env")

DB_PATH = Path(os.environ.get("STOREROOM_DB_PATH", APP_DIR / "storeroom.db"))
BACKUP_DIR = Path(os.environ.get("STOREROOM_BACKUP_DIR", APP_DIR / "backups"))
EXPORT_DIR = Path(os.environ.get("STOREROOM_EXPORT_DIR", APP_DIR / "exports"))
UPLOAD_DIR = Path(os.environ.get("STOREROOM_UPLOAD_DIR", APP_DIR / "uploads"))
IMPORT_PREVIEW_DIR = Path(os.environ.get("STOREROOM_IMPORT_PREVIEW_DIR", APP_DIR / "import_previews"))
PENDING_TTL_DAYS = 2
PUBLIC_BASE_URL = os.environ.get("PUBLIC_BASE_URL", "http://localhost:8765").rstrip("/")
BACKUP_KEEP_COUNT = 30
LOG_RETENTION_DAYS = 365
ADMIN_USER = os.environ.get("STOREROOM_ADMIN_USER", "admin")
ADMIN_PASSWORD = os.environ.get("STOREROOM_ADMIN_PASSWORD", "change-me-after-deploy")
ADMIN_TOKEN_TTL_SECONDS = 24 * 60 * 60
ADMIN_SECRET_FILE = Path(os.environ.get("STOREROOM_ADMIN_SECRET_FILE", APP_DIR / ".admin_secret"))
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
WECOM_ERP_WEBHOOK = os.environ.get("WECOM_ERP_WEBHOOK", "")
WECOM_NOTIFY_TIMEOUT_SECONDS = float(os.environ.get("WECOM_NOTIFY_TIMEOUT_SECONDS", "3"))
WECOM_NOTIFY_DRY_RUN = os.environ.get("WECOM_NOTIFY_DRY_RUN", "").lower() in {"1", "true", "yes"}
WECOM_NOTIFY_MAX_ROWS = int(os.environ.get("WECOM_NOTIFY_MAX_ROWS", "20"))

STORAGE_STATUSES = {"在库"}
OUTGOING_KEYWORDS = ("出库", "借用", "发货")
RETURN_KEYWORDS = ("归还", "入库", "退回")
CREATE_INBOUND_KEYWORDS = ("新增", "新入库", "入库", "采购", "到货", "新到")
IMPORT_TEMPLATE_HEADERS = [
    "序列号",
    "物料编码",
    "物料名称",
    "规格型号",
    "供应商",
    "批号",
    "仓位",
    "盘点结果",
    "保管人",
    "最后操作时间",
    "备注",
]
IMPORT_FIELD_ALIASES = {
    "serial_number": ["序列号", "SN", "sn", "serial_number", "Serial Number"],
    "material_code": ["物料编码", "物料代码", "编码", "material_code"],
    "material_name": ["物料名称", "名称", "物料", "material_name"],
    "model": ["规格型号", "规格", "型号", "model"],
    "supplier": ["供应商", "厂商", "supplier"],
    "batch_no": ["批号", "批次", "batch_no"],
    "warehouse_category": ["仓位", "类别", "仓位类别", "warehouse_category"],
    "current_location": ["盘点结果", "当前位置", "位置", "存放位置", "current_location"],
    "inventory_status": ["库存状态", "状态", "inventory_status"],
    "keeper": ["保管人", "借用人", "负责人", "keeper"],
    "last_operated_at": ["最后操作时间", "最近操作时间", "操作时间", "last_operated_at"],
    "remark": ["备注", "说明", "remark"],
}


def now_text() -> str:
    return datetime.now().replace(microsecond=0).isoformat()


def clean(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u3000", " ").strip()
    return re.sub(r"[ \t]+", " ", text)


def normalize_serial(value: Any) -> str:
    text = clean(value).replace("－", "-").replace("—", "-").replace("–", "-")
    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]
    return text


def extract_serials_from_text(text: str) -> list[str]:
    text = clean(text)
    if not text:
        return []
    candidates = re.findall(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+){1,}|[A-Za-z]{2,}[A-Za-z0-9]{6,}|\d{10,}", text)
    serials: list[str] = []
    seen: set[str] = set()
    for candidate in candidates:
        serial = normalize_serial(candidate)
        key = serial.upper()
        if serial and key not in seen:
            serials.append(serial)
            seen.add(key)
    return serials


def wants_log_query(payload: dict[str, Any]) -> bool:
    operation = clean(payload.get("operation") or payload.get("operation_type"))
    raw_text = clean(payload.get("raw_text") or payload.get("text") or payload.get("query_text"))
    text = f"{operation} {raw_text}"
    return any(keyword in text for keyword in ["流水", "操作记录", "出入库记录", "历史记录", "变更记录", "记录"])


def wants_export_query(payload: dict[str, Any]) -> bool:
    operation = clean(payload.get("operation") or payload.get("operation_type"))
    raw_text = clean(payload.get("raw_text") or payload.get("text") or payload.get("query_text"))
    text = f"{operation} {raw_text}".lower()
    return "导出" in text and any(keyword in text for keyword in ["excel", "xlsx", "表格", "清单", "库存"])


def compact_alias(text: str) -> str:
    return re.sub(r"[\s（）()【】\[\]_.·,，;；:/\\-]+", "", clean(text)).lower()


def connect() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def ensure_runtime_tables() -> None:
    with connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS pending_operations (
                id TEXT PRIMARY KEY,
                user_key TEXT NOT NULL,
                created_at TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                payload_json TEXT NOT NULL,
                preview_json TEXT NOT NULL,
                confirmed_at TEXT,
                note TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_pending_operations_user_status
            ON pending_operations(user_key, status, created_at)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS import_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                event_type TEXT NOT NULL,
                preview_id TEXT,
                filename TEXT,
                imported_count INTEGER DEFAULT 0,
                skipped_missing_serial INTEGER DEFAULT 0,
                duplicate_count INTEGER DEFAULT 0,
                added_count INTEGER DEFAULT 0,
                removed_count INTEGER DEFAULT 0,
                changed_count INTEGER DEFAULT 0,
                backup_path TEXT,
                operator TEXT,
                note TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS notification_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                event_type TEXT NOT NULL,
                batch_id TEXT,
                operation_type TEXT,
                updated_count INTEGER DEFAULT 0,
                channel TEXT,
                status TEXT NOT NULL,
                response_code INTEGER,
                response_text TEXT,
                note TEXT
            )
            """
        )
        conn.commit()


def row_to_dict(row: sqlite3.Row | None) -> dict[str, Any] | None:
    if row is None:
        return None
    return {key: row[key] for key in row.keys()}


def operation_kind(text: str) -> str:
    text = clean(text)
    if not text:
        return ""
    if any(keyword in text for keyword in RETURN_KEYWORDS):
        return "return"
    if any(keyword in text for keyword in OUTGOING_KEYWORDS):
        return "outgoing"
    return ""


def infer_operation_from_text(operation: str, raw_text: str) -> str:
    operation = clean(operation)
    if operation and operation not in {"更新", "未识别", "解析失败"}:
        return operation
    raw_text = clean(raw_text)
    if any(keyword in raw_text for keyword in RETURN_KEYWORDS):
        return "归还入库"
    if "借用" in raw_text:
        return "借用出库"
    if "发货" in raw_text:
        return "出库"
    if "出库" in raw_text:
        return "出库"
    return operation


def pending_user_key(payload: dict[str, Any]) -> str:
    return (
        clean(payload.get("user_key"))
        or clean(payload.get("user_id"))
        or clean(payload.get("conversation_id"))
        or clean(payload.get("operator"))
        or "default"
    )


def expire_old_pending(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        UPDATE pending_operations
        SET status = 'expired'
        WHERE status = 'pending' AND expires_at < ?
        """,
        (now_text(),),
    )


def store_pending_operation(payload: dict[str, Any], preview: dict[str, Any]) -> dict[str, str]:
    created_at = now_text()
    expires_at = (datetime.now() + timedelta(days=PENDING_TTL_DAYS)).replace(microsecond=0).isoformat()
    pending_id = "P" + datetime.now().strftime("%Y%m%d%H%M%S") + uuid.uuid4().hex[:6].upper()
    user_key = pending_user_key(payload)
    stored_payload = dict(payload)
    stored_payload["confirm"] = True
    stored_payload["user_key"] = user_key

    with connect() as conn:
        expire_old_pending(conn)
        conn.execute(
            """
            INSERT INTO pending_operations(
                id, user_key, created_at, expires_at, status, payload_json, preview_json
            )
            VALUES (?, ?, ?, ?, 'pending', ?, ?)
            """,
            (
                pending_id,
                user_key,
                created_at,
                expires_at,
                json.dumps(stored_payload, ensure_ascii=False),
                json.dumps(preview, ensure_ascii=False),
            ),
        )
        conn.commit()

    return {"pending_id": pending_id, "expires_at": expires_at}


def load_pending_operation(payload: dict[str, Any]) -> dict[str, Any] | None:
    user_key = pending_user_key(payload)
    pending_id = clean(payload.get("pending_id"))
    with connect() as conn:
        expire_old_pending(conn)
        if pending_id:
            row = conn.execute(
                """
                SELECT *
                FROM pending_operations
                WHERE id = ? AND status = 'pending'
                LIMIT 1
                """,
                (pending_id,),
            ).fetchone()
        else:
            row = conn.execute(
                """
                SELECT *
                FROM pending_operations
                WHERE user_key = ? AND status = 'pending'
                ORDER BY created_at DESC
                LIMIT 1
                """,
                (user_key,),
            ).fetchone()
        conn.commit()

    if row is None:
        return None
    return {
        "id": row["id"],
        "user_key": row["user_key"],
        "payload": json.loads(row["payload_json"]),
        "preview": json.loads(row["preview_json"]),
    }


def mark_pending_operation(pending_id: str, status: str, note: str = "") -> None:
    with connect() as conn:
        conn.execute(
            """
            UPDATE pending_operations
            SET status = ?, confirmed_at = ?, note = ?
            WHERE id = ?
            """,
            (status, now_text(), note, pending_id),
        )
        conn.commit()


def list_backup_files() -> list[Path]:
    if not BACKUP_DIR.exists():
        return []
    return sorted(
        [path for path in BACKUP_DIR.glob("storeroom*.db") if path.is_file()],
        key=lambda path: (path.stat().st_mtime, path.name),
        reverse=True,
    )


def prune_backups(keep_count: int = BACKUP_KEEP_COUNT) -> None:
    backups = list_backup_files()
    for path in backups[keep_count:]:
        try:
            path.unlink()
        except OSError:
            pass


def backup_database(reason: str = "backup", prune: bool = True) -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    reason_slug = re.sub(r"[^A-Za-z0-9_]+", "_", reason).strip("_") or "backup"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = BACKUP_DIR / f"storeroom_{timestamp}_{reason_slug}_{uuid.uuid4().hex[:6]}.db"
    shutil.copy2(DB_PATH, backup_path)
    if prune:
        prune_backups()
    return backup_path


def markdown_cell(value: Any) -> str:
    text = _cell(value) if "_cell" in globals() else clean(value)
    return text.replace("\r", " ").replace("\n", " ").replace("`", "'")


def build_erp_notification_markdown(
    *,
    batch_id: str,
    operation: str,
    created_at: str,
    operator: str,
    department: str,
    reason: str,
    raw_text: str,
    updates: list[dict[str, Any]],
) -> str:
    lines = [
        "## 北京库房库存变更",
        f"> 批次：`{markdown_cell(batch_id)}`",
        f"> 操作：<font color=\"warning\">{markdown_cell(operation)}</font>",
        f"> 时间：{markdown_cell(created_at)}",
        f"> 操作人：{markdown_cell(operator) or '-'}",
        f"> 部门/人员：{markdown_cell(department) or '-'}",
        f"> 数量：{len(updates)} 条",
    ]
    if reason:
        lines.append(f"> 原因：{markdown_cell(reason)}")
    if raw_text:
        lines.append(f"> 原始指令：{markdown_cell(raw_text)[:300]}")

    lines.extend(
        [
            "",
            "| 序列号 | 物料 | 规格 | 原位置 | 新位置 | 原状态 | 新状态 |",
            "| --- | --- | --- | --- | --- | --- | --- |",
        ]
    )
    for item in updates[:WECOM_NOTIFY_MAX_ROWS]:
        values = [
            item.get("serial_number"),
            item.get("material_name"),
            item.get("model"),
            item.get("from_location"),
            item.get("to_location"),
            item.get("from_status"),
            item.get("to_status"),
        ]
        lines.append("| " + " | ".join(markdown_cell(value) for value in values) + " |")
    if len(updates) > WECOM_NOTIFY_MAX_ROWS:
        lines.append("")
        lines.append(f"> 仅展示前 {WECOM_NOTIFY_MAX_ROWS} 条，完整明细请查流水或导出 Excel。")
    lines.append("")
    lines.append("> 请 ERP 管理员按以上变更同步 ERP 库存。")
    content = "\n".join(lines)
    encoded = content.encode("utf-8")
    if len(encoded) > 3500:
        content = content[:2500] + "\n\n> 内容较长已截断，完整明细请查流水或导出 Excel。"
    return content


def record_notification_log(
    *,
    batch_id: str,
    operation: str,
    updated_count: int,
    status: str,
    response_code: int | None = None,
    response_text: str = "",
    note: str = "",
) -> None:
    try:
        with connect() as conn:
            conn.execute(
                """
                INSERT INTO notification_logs(
                    created_at, event_type, batch_id, operation_type, updated_count,
                    channel, status, response_code, response_text, note
                )
                VALUES (?, 'erp_wecom_change', ?, ?, ?, 'wecom_webhook', ?, ?, ?, ?)
                """,
                (
                    now_text(),
                    batch_id,
                    operation,
                    updated_count,
                    status,
                    response_code,
                    response_text[:1000],
                    note[:1000],
                ),
            )
            conn.commit()
    except Exception as exc:
        print(f"{now_text()} notification log failed: {exc}", flush=True)


def send_erp_change_notification(
    *,
    batch_id: str,
    operation: str,
    created_at: str,
    operator: str,
    department: str,
    reason: str,
    raw_text: str,
    updates: list[dict[str, Any]],
) -> dict[str, Any]:
    if not updates:
        return {"enabled": False, "sent": False, "status": "skipped_empty"}
    if not WECOM_ERP_WEBHOOK:
        return {"enabled": False, "sent": False, "status": "disabled"}

    content = build_erp_notification_markdown(
        batch_id=batch_id,
        operation=operation,
        created_at=created_at,
        operator=operator,
        department=department,
        reason=reason,
        raw_text=raw_text,
        updates=updates,
    )
    if WECOM_NOTIFY_DRY_RUN:
        record_notification_log(
            batch_id=batch_id,
            operation=operation,
            updated_count=len(updates),
            status="dry_run",
            note=content,
        )
        return {"enabled": True, "sent": False, "status": "dry_run"}

    body = json.dumps(
        {"msgtype": "markdown", "markdown": {"content": content}},
        ensure_ascii=False,
    ).encode("utf-8")
    request = Request(
        WECOM_ERP_WEBHOOK,
        data=body,
        headers={"Content-Type": "application/json; charset=utf-8"},
        method="POST",
    )
    try:
        with urlopen(request, timeout=WECOM_NOTIFY_TIMEOUT_SECONDS) as response:
            response_text = response.read().decode("utf-8", errors="replace")
            response_code = int(response.status)
        try:
            payload = json.loads(response_text)
        except json.JSONDecodeError:
            payload = {}
        ok = response_code == 200 and int(payload.get("errcode", -1)) == 0
        status = "sent" if ok else "failed"
        record_notification_log(
            batch_id=batch_id,
            operation=operation,
            updated_count=len(updates),
            status=status,
            response_code=response_code,
            response_text=response_text,
        )
        return {
            "enabled": True,
            "sent": ok,
            "status": status,
            "response_code": response_code,
            "response": response_text[:300],
        }
    except Exception as exc:
        record_notification_log(
            batch_id=batch_id,
            operation=operation,
            updated_count=len(updates),
            status="failed",
            note=str(exc),
        )
        return {"enabled": True, "sent": False, "status": "failed", "message": str(exc)}


def prune_operation_logs(conn: sqlite3.Connection) -> int:
    cutoff = (datetime.now() - timedelta(days=LOG_RETENTION_DAYS)).replace(microsecond=0).isoformat()
    cursor = conn.execute("DELETE FROM operation_logs WHERE created_at < ?", (cutoff,))
    return int(cursor.rowcount if cursor.rowcount is not None else 0)


def load_admin_secret() -> bytes:
    if ADMIN_SECRET_FILE.exists():
        secret = ADMIN_SECRET_FILE.read_text(encoding="utf-8").strip()
        if secret:
            return secret.encode("utf-8")
    secret = secrets.token_urlsafe(48)
    ADMIN_SECRET_FILE.write_text(secret, encoding="utf-8")
    try:
        os.chmod(ADMIN_SECRET_FILE, 0o600)
    except OSError:
        pass
    return secret.encode("utf-8")


def b64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).decode("ascii").rstrip("=")


def b64url_decode(text: str) -> bytes:
    padding = "=" * (-len(text) % 4)
    return base64.urlsafe_b64decode((text + padding).encode("ascii"))


def make_admin_token() -> str:
    expires_at = int(time.time()) + ADMIN_TOKEN_TTL_SECONDS
    nonce = secrets.token_urlsafe(8)
    body = f"{expires_at}:{nonce}"
    signature = hmac.new(load_admin_secret(), body.encode("utf-8"), hashlib.sha256).hexdigest()
    return b64url_encode(f"{body}:{signature}".encode("utf-8"))


def verify_admin_token(token: str) -> tuple[bool, str]:
    token = clean(token)
    if not token:
        return False, "缺少管理链接 token。请重新让机器人发送导入/导出管理链接。"
    try:
        decoded = b64url_decode(token).decode("utf-8")
        expires_at_text, nonce, signature = decoded.split(":", 2)
        expires_at = int(expires_at_text)
    except Exception:
        return False, "管理链接格式无效。请重新让机器人发送导入/导出管理链接。"
    if expires_at < int(time.time()):
        return False, "管理链接已过期。请重新让机器人发送导入/导出管理链接。"
    body = f"{expires_at}:{nonce}"
    expected = hmac.new(load_admin_secret(), body.encode("utf-8"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(signature, expected):
        return False, "管理链接签名无效。请重新让机器人发送导入/导出管理链接。"
    return True, ""


def admin_page_url() -> str:
    return f"{PUBLIC_BASE_URL}/admin?token={make_admin_token()}"


def wants_admin_query(payload: dict[str, Any]) -> bool:
    operation = clean(payload.get("operation") or payload.get("operation_type"))
    raw_text = clean(payload.get("raw_text") or payload.get("text") or payload.get("query_text"))
    text = f"{operation} {raw_text}"
    return any(keyword in text for keyword in ["导入", "导出", "备份", "恢复", "管理页面", "库存管理"])


def admin_link_result() -> dict[str, Any]:
    return {
        "ok": True,
        "admin_url": admin_page_url(),
        "expires_in_hours": ADMIN_TOKEN_TTL_SECONDS // 3600,
        "username": ADMIN_USER,
    }


def format_admin_link_text(result: dict[str, Any]) -> str:
    if not result.get("ok"):
        return f"生成管理链接失败：{_cell(result.get('message'))}"
    return "\n".join(
        [
            "已生成库存管理链接，可在页面中导入、导出或恢复备份。",
            f"有效期：{result.get('expires_in_hours', 24)} 小时",
            f"账号：{_cell(result.get('username'))}",
            "密码：请使用已配置的管理密码",
            f"链接：{_cell(result.get('admin_url'))}",
        ]
    )


def derive_status(location: str) -> str:
    location = clean(location)
    if not location:
        return "未知"
    if "盘亏" in location:
        return "盘亏"
    if "厂商" in location or "故障" in location or "维修" in location or "返修" in location:
        return "维修"
    if location.startswith("发") or "已发货" in location or "发货" in location or "出库" in location:
        return "已出库"
    if "借" in location or "行业部" in location:
        return "借用"
    if "柜" in location or "库房" in location or "会议室" in location or location in {"库房", "顶柜", "凤凰", "展厅", "机房"}:
        return "在库"
    return "借用"


def infer_keeper_from_location(location: str, status: str) -> str:
    location = clean(location)
    status = clean(status)
    if status in {"借用", "维修"}:
        return location
    if status == "已出库" and location not in {"已发货", "发货"}:
        return location
    return ""


def cell_col_index(cell_ref: str) -> int:
    match = re.match(r"([A-Za-z]+)", cell_ref or "")
    if not match:
        return 0
    index = 0
    for char in match.group(1).upper():
        index = index * 26 + ord(char) - 64
    return max(0, index - 1)


def xlsx_shared_strings(archive: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    values: list[str] = []
    for si in root.findall(f"{ns}si"):
        texts = [node.text or "" for node in si.iter(f"{ns}t")]
        values.append("".join(texts))
    return values


def xlsx_cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    cell_type = cell.attrib.get("t", "")
    if cell_type == "inlineStr":
        return clean("".join(node.text or "" for node in cell.iter(f"{ns}t")))
    value_node = cell.find(f"{ns}v")
    value = value_node.text if value_node is not None else ""
    if cell_type == "s":
        try:
            return clean(shared_strings[int(value)])
        except Exception:
            return ""
    if cell_type == "str":
        return clean(value)
    return clean(value)


def read_xlsx_first_sheet(path: Path) -> dict[str, Any]:
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel_ns = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    rid_key = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        sheet_nodes = workbook.findall(f"{ns}sheets/{ns}sheet")
        if not sheet_nodes:
            raise ValueError("Excel 文件中没有可读取的 sheet")
        first_sheet = sheet_nodes[0]
        sheet_name = first_sheet.attrib.get("name", "Sheet1")
        rid = first_sheet.attrib.get(rid_key, "")

        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        target = ""
        for rel in rels.findall(f"{rel_ns}Relationship"):
            if rel.attrib.get("Id") == rid:
                target = rel.attrib.get("Target", "")
                break
        if not target:
            raise ValueError("无法定位第一个 sheet 的内容")
        sheet_path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(f"xl/{target}")

        shared_strings = xlsx_shared_strings(archive)
        sheet_root = ET.fromstring(archive.read(sheet_path))
        raw_rows: list[dict[str, Any]] = []
        for row_node in sheet_root.findall(f"{ns}sheetData/{ns}row"):
            row_number = int(row_node.attrib.get("r", len(raw_rows) + 1))
            values: list[str] = []
            for cell in row_node.findall(f"{ns}c"):
                col_index = cell_col_index(cell.attrib.get("r", ""))
                while len(values) <= col_index:
                    values.append("")
                values[col_index] = xlsx_cell_value(cell, shared_strings)
            raw_rows.append({"row_number": row_number, "values": values})

    header_index = None
    for idx, row in enumerate(raw_rows):
        if any(clean(value) for value in row["values"]):
            header_index = idx
            break
    if header_index is None:
        raise ValueError("Excel 第一个 sheet 为空")
    headers = [clean(value) for value in raw_rows[header_index]["values"]]
    data_rows = raw_rows[header_index + 1 :]
    return {
        "sheet_name": sheet_name,
        "sheet_count": len(sheet_nodes),
        "headers": headers,
        "rows": data_rows,
    }


def header_index_map(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for index, header in enumerate(headers):
        key = compact_alias(header)
        if key and key not in mapping:
            mapping[key] = index
    return mapping


def import_row_value(values: list[str], headers: dict[str, int], field: str) -> str:
    for alias in IMPORT_FIELD_ALIASES[field]:
        index = headers.get(compact_alias(alias))
        if index is not None and index < len(values):
            return clean(values[index])
    return ""


def row_sample(values: list[str]) -> str:
    sample = [clean(value) for value in values if clean(value)]
    return " | ".join(sample[:6])


def fetch_current_assets() -> dict[str, dict[str, Any]]:
    with connect() as conn:
        rows = conn.execute("SELECT * FROM assets").fetchall()
    return {clean(row["serial_number"]).upper(): row_to_dict(row) or {} for row in rows}


def summarize_import_changes(new_assets: list[dict[str, Any]]) -> dict[str, Any]:
    current_assets = fetch_current_assets()
    new_by_serial = {asset["serial_number"].upper(): asset for asset in new_assets}
    tracked_fields = [
        "serial_number",
        "material_code",
        "material_name",
        "model",
        "supplier",
        "batch_no",
        "warehouse_category",
        "current_location",
        "inventory_status",
        "keeper",
        "last_operated_at",
        "remark",
    ]
    added = [asset for key, asset in new_by_serial.items() if key not in current_assets]
    removed = [asset for key, asset in current_assets.items() if key not in new_by_serial]
    changed: list[dict[str, Any]] = []
    for key, asset in new_by_serial.items():
        old = current_assets.get(key)
        if not old:
            continue
        changed_fields = [
            field
            for field in tracked_fields
            if clean(old.get(field)) != clean(asset.get(field))
        ]
        if changed_fields:
            changed.append(
                {
                    "serial_number": asset["serial_number"],
                    "material_name": asset.get("material_name"),
                    "changed_fields": changed_fields[:8],
                    "old_location": old.get("current_location"),
                    "new_location": asset.get("current_location"),
                    "old_status": old.get("inventory_status"),
                    "new_status": asset.get("inventory_status"),
                }
            )

    status_counts: dict[str, int] = {}
    location_counts: dict[str, int] = {}
    for asset in new_assets:
        status = clean(asset.get("inventory_status")) or "未知"
        location = clean(asset.get("current_location")) or "未知"
        status_counts[status] = status_counts.get(status, 0) + 1
        location_counts[location] = location_counts.get(location, 0) + 1

    top_locations = sorted(location_counts.items(), key=lambda item: (-item[1], item[0]))[:20]
    return {
        "current_count": len(current_assets),
        "new_count": len(new_assets),
        "added_count": len(added),
        "removed_count": len(removed),
        "changed_count": len(changed),
        "added_samples": added[:30],
        "removed_samples": removed[:30],
        "changed_samples": changed[:30],
        "status_counts": status_counts,
        "top_locations": top_locations,
    }


def save_import_preview(preview: dict[str, Any]) -> None:
    IMPORT_PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    path = IMPORT_PREVIEW_DIR / f"{preview['preview_id']}.json"
    path.write_text(json.dumps(preview, ensure_ascii=False), encoding="utf-8")


def load_import_preview(preview_id: str) -> dict[str, Any]:
    preview_id = re.sub(r"[^A-Za-z0-9_-]", "", preview_id)
    if not preview_id:
        raise ValueError("缺少导入预览 ID")
    path = IMPORT_PREVIEW_DIR / f"{preview_id}.json"
    if not path.exists():
        raise ValueError("导入预览不存在或已被清理，请重新上传")
    preview = json.loads(path.read_text(encoding="utf-8"))
    created_at = datetime.fromisoformat(preview["created_at"])
    if created_at + timedelta(seconds=ADMIN_TOKEN_TTL_SECONDS) < datetime.now():
        raise ValueError("导入预览已超过 24 小时，请重新上传")
    return preview


def build_import_preview(upload_path: Path, filename: str) -> dict[str, Any]:
    workbook = read_xlsx_first_sheet(upload_path)
    headers = workbook["headers"]
    header_map = header_index_map(headers)
    preview_id = "I" + datetime.now().strftime("%Y%m%d%H%M%S") + uuid.uuid4().hex[:6].upper()
    created_at = now_text()
    issues: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    skipped_missing_serial: list[dict[str, Any]] = []
    duplicates: list[dict[str, Any]] = []
    assets: list[dict[str, Any]] = []
    seen_serials: dict[str, int] = {}

    if workbook["sheet_count"] != 1:
        warnings.append(
            {
                "message": f"检测到 {workbook['sheet_count']} 个 sheet。系统只读取第一个 sheet：{workbook['sheet_name']}，建议导入文件只保留一个 sheet。",
            }
        )

    if all(compact_alias(alias) not in header_map for alias in IMPORT_FIELD_ALIASES["serial_number"]):
        issues.append({"message": "未找到必需表头：序列号。请按标准模板修改后重新上传。"})

    imported_at = created_at
    if not issues:
        for row in workbook["rows"]:
            row_number = int(row["row_number"])
            values = row["values"]
            if not any(clean(value) for value in values):
                continue
            serial = normalize_serial(import_row_value(values, header_map, "serial_number"))
            if not serial:
                skipped_missing_serial.append({"row": row_number, "sample": row_sample(values)})
                continue
            serial_key = serial.upper()
            if serial_key in seen_serials:
                duplicates.append(
                    {
                        "serial_number": serial,
                        "row": row_number,
                        "first_row": seen_serials[serial_key],
                    }
                )
                continue
            seen_serials[serial_key] = row_number

            current_location = import_row_value(values, header_map, "current_location")
            inventory_status = import_row_value(values, header_map, "inventory_status") or derive_status(current_location)
            keeper = import_row_value(values, header_map, "keeper") or infer_keeper_from_location(current_location, inventory_status)
            assets.append(
                {
                    "serial_number": serial,
                    "material_code": import_row_value(values, header_map, "material_code"),
                    "material_name": import_row_value(values, header_map, "material_name"),
                    "model": import_row_value(values, header_map, "model"),
                    "supplier": import_row_value(values, header_map, "supplier"),
                    "batch_no": import_row_value(values, header_map, "batch_no"),
                    "warehouse_category": import_row_value(values, header_map, "warehouse_category"),
                    "current_location": current_location,
                    "inventory_status": inventory_status or "未知",
                    "keeper": keeper,
                    "last_operated_at": import_row_value(values, header_map, "last_operated_at"),
                    "remark": import_row_value(values, header_map, "remark"),
                    "source_row": row_number,
                    "imported_at": imported_at,
                    "updated_at": imported_at,
                }
            )

    summary = summarize_import_changes(assets) if not issues else {
        "current_count": len(fetch_current_assets()),
        "new_count": 0,
        "added_count": 0,
        "removed_count": 0,
        "changed_count": 0,
        "added_samples": [],
        "removed_samples": [],
        "changed_samples": [],
        "status_counts": {},
        "top_locations": [],
    }
    can_import = not issues and not duplicates
    preview = {
        "preview_id": preview_id,
        "created_at": created_at,
        "filename": filename,
        "sheet_name": workbook["sheet_name"],
        "sheet_count": workbook["sheet_count"],
        "headers": headers,
        "required_headers": IMPORT_TEMPLATE_HEADERS,
        "can_import": can_import,
        "issues": issues,
        "warnings": warnings,
        "skipped_missing_serial": skipped_missing_serial[:200],
        "skipped_missing_serial_count": len(skipped_missing_serial),
        "duplicates": duplicates[:200],
        "duplicate_count": len(duplicates),
        "assets": assets,
        "summary": summary,
    }
    save_import_preview(preview)
    return preview


def confirm_import_preview(preview_id: str, operator: str) -> dict[str, Any]:
    preview = load_import_preview(preview_id)
    if not preview.get("can_import"):
        return {
            "ok": False,
            "message": "当前预览存在阻断问题，不能导入。请修正 Excel 后重新上传。",
            "preview": preview,
        }

    assets = preview.get("assets") or []
    created_at = now_text()
    backup_path = backup_database("before_import", prune=False)
    with connect() as conn:
        conn.execute("BEGIN")
        pruned_logs = prune_operation_logs(conn)
        conn.execute("DELETE FROM assets")
        conn.executemany(
            """
            INSERT INTO assets(
                serial_number, material_code, material_name, model, supplier, batch_no,
                warehouse_category, current_location, inventory_status, keeper,
                last_operated_at, remark, source_row, imported_at, updated_at
            )
            VALUES (
                :serial_number, :material_code, :material_name, :model, :supplier, :batch_no,
                :warehouse_category, :current_location, :inventory_status, :keeper,
                :last_operated_at, :remark, :source_row, :imported_at, :updated_at
            )
            """,
            assets,
        )
        conn.execute(
            """
            INSERT INTO import_events(
                created_at, event_type, preview_id, filename, imported_count,
                skipped_missing_serial, duplicate_count, added_count, removed_count,
                changed_count, backup_path, operator, note
            )
            VALUES (?, 'import_inventory', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                created_at,
                preview["preview_id"],
                preview["filename"],
                len(assets),
                preview.get("skipped_missing_serial_count", 0),
                preview.get("duplicate_count", 0),
                preview["summary"].get("added_count", 0),
                preview["summary"].get("removed_count", 0),
                preview["summary"].get("changed_count", 0),
                str(backup_path),
                operator,
                f"导入时清理一年以前流水 {pruned_logs} 条",
            ),
        )
        conn.commit()
    prune_backups()
    return {
        "ok": True,
        "imported_count": len(assets),
        "backup": str(backup_path),
        "pruned_logs": pruned_logs,
        "summary": preview["summary"],
        "committed_at": created_at,
    }


def restore_backup(backup_name: str, operator: str) -> dict[str, Any]:
    safe_name = Path(backup_name).name
    backup_path = (BACKUP_DIR / safe_name).resolve()
    backup_root = BACKUP_DIR.resolve()
    if backup_path.parent != backup_root or not backup_path.exists() or not backup_path.is_file():
        return {"ok": False, "message": "备份文件不存在"}

    created_at = now_text()
    current_backup = backup_database("before_restore", prune=False)
    shutil.copy2(backup_path, DB_PATH)
    ensure_runtime_tables()
    with connect() as conn:
        pruned_logs = prune_operation_logs(conn)
        conn.execute(
            """
            INSERT INTO import_events(
                created_at, event_type, filename, backup_path, operator, note
            )
            VALUES (?, 'restore_backup', ?, ?, ?, ?)
            """,
            (
                created_at,
                backup_path.name,
                str(current_backup),
                operator,
                f"恢复备份 {backup_path.name}；恢复后清理一年以前流水 {pruned_logs} 条",
            ),
        )
        conn.commit()
    prune_backups()
    return {
        "ok": True,
        "restored_from": backup_path.name,
        "current_backup": str(current_backup),
        "pruned_logs": pruned_logs,
        "restored_at": created_at,
    }


def resolve_location(conn: sqlite3.Connection, value: str) -> str:
    value = clean(value)
    if not value:
        return ""
    normalized = compact_alias(value)
    row = conn.execute(
        """
        SELECT standard_location
        FROM location_aliases
        WHERE normalized_alias = ?
        ORDER BY id
        LIMIT 1
        """,
        (normalized,),
    ).fetchone()
    return row["standard_location"] if row else value


def infer_location_from_text(conn: sqlite3.Connection, text: str) -> str:
    normalized_text = compact_alias(text)
    if not normalized_text:
        return ""
    rows = conn.execute(
        """
        SELECT alias AS term, standard_location AS value
        FROM location_aliases
        UNION ALL
        SELECT current_location AS term, current_location AS value
        FROM assets
        WHERE current_location IS NOT NULL AND current_location != ''
        GROUP BY current_location
        """
    ).fetchall()
    candidates: list[str] = []
    for row in rows:
        term = clean(row["term"])
        value = clean(row["value"])
        term_key = compact_alias(term)
        if term_key and term_key in normalized_text:
            candidates.append(value)
    if not candidates:
        return ""
    return sorted(dict.fromkeys(candidates), key=lambda item: len(compact_alias(item)), reverse=True)[0]


def resolve_material(conn: sqlite3.Connection, value: str) -> dict[str, str]:
    value = clean(value)
    if not value:
        return {"input": "", "standard_material_name": "", "model_keyword": ""}
    normalized = compact_alias(value)
    row = conn.execute(
        """
        SELECT standard_material_name, model_keyword
        FROM material_aliases
        WHERE normalized_alias = ?
        ORDER BY sample_count DESC, id
        LIMIT 1
        """,
        (normalized,),
    ).fetchone()
    if row:
        return {
            "input": value,
            "standard_material_name": row["standard_material_name"] or value,
            "model_keyword": row["model_keyword"] or "",
        }
    return {"input": value, "standard_material_name": value, "model_keyword": ""}


def infer_target(payload: dict[str, Any], conn: sqlite3.Connection) -> dict[str, str]:
    operation = infer_operation_from_text(
        clean(payload.get("operation") or payload.get("operation_type")),
        clean(payload.get("raw_text") or payload.get("text")),
    )
    department = clean(payload.get("department") or payload.get("person_or_department") or payload.get("keeper"))
    explicit_location = clean(payload.get("location") or payload.get("to_location") or payload.get("current_location"))
    explicit_status = clean(payload.get("status") or payload.get("inventory_status"))

    if explicit_location:
        target_location = resolve_location(conn, explicit_location)
    elif department:
        target_location = resolve_location(conn, department)
    elif any(keyword in operation for keyword in RETURN_KEYWORDS):
        target_location = "库房"
    elif "借用" in operation:
        target_location = department or "借用方未填写"
    elif "出库" in operation:
        target_location = department or "已发货"
    else:
        target_location = explicit_location or department or ""

    if explicit_status:
        target_status = explicit_status
    elif any(keyword in operation for keyword in RETURN_KEYWORDS):
        target_status = "在库"
    elif "借用" in operation:
        target_status = "借用"
    elif "出库" in operation or "发货" in operation:
        target_status = "已出库"
    elif "盘点" in operation or "修正" in operation or "调拨" in operation:
        target_status = derive_status(target_location)
    else:
        target_status = derive_status(target_location)

    keeper = ""
    if target_status in {"借用", "维修"}:
        keeper = department or target_location
    elif target_status == "已出库" and target_location not in {"已发货", "发货"}:
        keeper = department or target_location

    return {
        "operation": operation or "更新",
        "department": department,
        "target_location": target_location,
        "target_status": target_status,
        "keeper": keeper,
    }


def flatten_items(payload: dict[str, Any]) -> list[dict[str, str]]:
    items = payload.get("items")
    flattened: list[dict[str, str]] = []

    if isinstance(items, list):
        for item in items:
            if isinstance(item, str):
                flattened.append({"serial_number": normalize_serial(item), "material_name": ""})
                continue
            if not isinstance(item, dict):
                continue
            material_name = clean(item.get("material_name") or item.get("name"))
            operation = clean(item.get("operation") or item.get("operation_type"))
            model = clean(item.get("model") or item.get("model_keyword") or item.get("spec") or item.get("specification"))
            supplier = clean(item.get("supplier") or item.get("vendor"))
            warehouse_category = clean(item.get("warehouse_category") or item.get("warehouse"))
            material_code = clean(item.get("material_code"))
            batch_no = clean(item.get("batch_no"))
            serials = item.get("serial_numbers") or item.get("serials") or item.get("serial_number")
            if isinstance(serials, str):
                serials = [serials]
            if isinstance(serials, list):
                for serial in serials:
                    flattened.append(
                        {
                            "serial_number": normalize_serial(serial),
                            "material_name": material_name,
                            "operation": operation,
                            "model": model,
                            "supplier": supplier,
                            "warehouse_category": warehouse_category,
                            "material_code": material_code,
                            "batch_no": batch_no,
                        }
                    )

    serial_numbers = payload.get("serial_numbers") or payload.get("serials")
    if isinstance(serial_numbers, str):
        serial_numbers = re.split(r"[\s,，;；]+", serial_numbers)
    if isinstance(serial_numbers, list):
        material_name = clean(payload.get("material_name"))
        for serial in serial_numbers:
            flattened.append(
                {
                    "serial_number": normalize_serial(serial),
                    "material_name": material_name,
                    "operation": clean(payload.get("operation") or payload.get("operation_type")),
                    "model": clean(payload.get("model") or payload.get("model_keyword") or payload.get("spec")),
                    "supplier": clean(payload.get("supplier") or payload.get("vendor")),
                    "warehouse_category": clean(payload.get("warehouse_category") or payload.get("warehouse")),
                    "material_code": clean(payload.get("material_code")),
                    "batch_no": clean(payload.get("batch_no")),
                }
            )

    if not flattened:
        raw_text = clean(payload.get("raw_text") or payload.get("text"))
        material_name = clean(payload.get("material_name") or payload.get("material"))
        operation = clean(payload.get("operation") or payload.get("operation_type"))
        for serial in extract_serials_from_text(raw_text):
            flattened.append(
                {
                    "serial_number": serial,
                    "material_name": material_name,
                    "operation": operation,
                    "model": clean(payload.get("model") or payload.get("model_keyword") or payload.get("spec")),
                    "supplier": clean(payload.get("supplier") or payload.get("vendor")),
                    "warehouse_category": clean(payload.get("warehouse_category") or payload.get("warehouse")),
                    "material_code": clean(payload.get("material_code")),
                    "batch_no": clean(payload.get("batch_no")),
                }
            )

    return [item for item in flattened if item["serial_number"]]


def has_mixed_write_operations(payload: dict[str, Any], items: list[dict[str, str]]) -> bool:
    if not items:
        return False
    kinds: set[str] = set()
    raw_text = clean(payload.get("raw_text") or payload.get("text"))
    if raw_text:
        has_return = any(keyword in raw_text for keyword in RETURN_KEYWORDS)
        has_outgoing = any(keyword in raw_text for keyword in OUTGOING_KEYWORDS)
        if has_return:
            kinds.add("return")
        if has_outgoing:
            kinds.add("outgoing")
    for item in items:
        kind = operation_kind(item.get("operation", ""))
        if kind:
            kinds.add(kind)
    payload_kind = operation_kind(clean(payload.get("operation") or payload.get("operation_type")))
    if payload_kind:
        kinds.add(payload_kind)
    return "return" in kinds and "outgoing" in kinds


def material_matches(asset: dict[str, Any], expected: dict[str, str]) -> bool:
    expected_name = expected.get("standard_material_name", "")
    model_keyword = expected.get("model_keyword", "")
    if not expected_name:
        return True
    asset_name = clean(asset.get("material_name"))
    asset_model = clean(asset.get("model"))
    if expected_name and expected_name not in asset_name and asset_name not in expected_name:
        return False
    if model_keyword and model_keyword not in asset_model:
        return False
    return True


def is_create_inbound(payload: dict[str, Any], target: dict[str, str]) -> bool:
    operation = clean(target.get("operation") or payload.get("operation") or payload.get("operation_type"))
    raw_text = clean(payload.get("raw_text") or payload.get("text"))
    text = f"{operation} {raw_text}"
    if any(keyword in text for keyword in OUTGOING_KEYWORDS):
        return False
    return any(keyword in text for keyword in CREATE_INBOUND_KEYWORDS)


def create_location(conn: sqlite3.Connection, payload: dict[str, Any]) -> str:
    explicit = clean(payload.get("location") or payload.get("to_location") or payload.get("current_location"))
    if explicit:
        return resolve_location(conn, explicit)
    raw_text = clean(payload.get("raw_text") or payload.get("text"))
    inferred = infer_location_from_text(conn, raw_text)
    return resolve_location(conn, inferred) if inferred else ""


def infer_warehouse_category(location: str, payload: dict[str, Any]) -> str:
    explicit = clean(payload.get("warehouse_category") or payload.get("warehouse"))
    if explicit:
        return explicit
    text = f"{location} {clean(payload.get('raw_text') or payload.get('text'))}"
    if "备机" in text:
        return "备机.北京"
    if "测试" in text:
        return "测试机.北京"
    if "销售" in text:
        return "北京库"
    return "北京库"


def create_asset_fields(
    conn: sqlite3.Connection,
    payload: dict[str, Any],
    item: dict[str, str],
    location: str,
    target: dict[str, str],
) -> dict[str, str]:
    material_input = clean(item.get("material_name") or payload.get("material_name") or payload.get("material"))
    resolved_material = resolve_material(conn, material_input)
    material_name = resolved_material["standard_material_name"] or material_input
    model = clean(
        item.get("model")
        or payload.get("model")
        or payload.get("model_keyword")
        or payload.get("spec")
        or payload.get("specification")
        or resolved_material["model_keyword"]
    )
    if resolved_material["model_keyword"] and resolved_material["model_keyword"] not in model:
        model = clean(f"{model} {resolved_material['model_keyword']}")
    status = clean(payload.get("status") or payload.get("inventory_status")) or derive_status(location)
    if status == "未知":
        status = target.get("target_status") or "在库"
    return {
        "material_code": clean(item.get("material_code") or payload.get("material_code")),
        "material_name": material_name,
        "model": model,
        "supplier": clean(item.get("supplier") or payload.get("supplier") or payload.get("vendor")),
        "batch_no": clean(item.get("batch_no") or payload.get("batch_no")),
        "warehouse_category": clean(item.get("warehouse_category") or infer_warehouse_category(location, payload)),
        "current_location": location,
        "inventory_status": status,
        "keeper": clean(payload.get("keeper")) or infer_keeper_from_location(location, status),
        "remark": clean(payload.get("remark") or payload.get("reason")),
    }


def build_preview(payload: dict[str, Any]) -> dict[str, Any]:
    with connect() as conn:
        items = flatten_items(payload)
        if has_mixed_write_operations(payload, items):
            return {
                "ok": False,
                "operation": "混合操作",
                "department": "",
                "target_location": "",
                "target_status": "",
                "total_input": len(items),
                "update_count": 0,
                "updates": [],
                "warnings": [],
                "errors": [
                    {
                        "serial_number": "",
                        "message": "同一条消息同时包含出库/借用/发货和入库/归还。为避免库存状态写错，请拆成两条消息分别处理。",
                    }
                ],
            }

        target = infer_target(payload, conn)
        allow_create_missing = is_create_inbound(payload, target)
        new_asset_location = create_location(conn, payload) if allow_create_missing else ""
        seen: set[str] = set()
        updates: list[dict[str, Any]] = []
        errors: list[dict[str, Any]] = []
        warnings: list[dict[str, Any]] = []

        if allow_create_missing and not items:
            errors.append(
                {
                    "serial_number": "",
                    "message": "新增/入库物料必须提供序列号。请补充序列号和当前位置后重新发送。",
                }
            )

        for item in items:
            serial = item["serial_number"]
            serial_key = serial.upper()
            if serial_key in seen:
                warnings.append({"serial_number": serial, "message": "输入中重复出现，后续重复项已忽略"})
                continue
            seen.add(serial_key)

            asset = row_to_dict(
                conn.execute(
                    """
                    SELECT *
                    FROM assets
                    WHERE serial_number = ?
                    """,
                    (serial,),
                ).fetchone()
            )

            if asset is None:
                if allow_create_missing:
                    if not new_asset_location:
                        errors.append(
                            {
                                "serial_number": serial,
                                "message": "数据库中未找到该序列号；如需新增入库，必须提供当前位置，例如“入库到库房/凤凰/小库房”。",
                            }
                        )
                        continue
                    fields = create_asset_fields(conn, payload, item, new_asset_location, target)
                    updates.append(
                        {
                            "action": "create",
                            "serial_number": serial,
                            "material_code": fields["material_code"],
                            "material_name": fields["material_name"],
                            "model": fields["model"],
                            "supplier": fields["supplier"],
                            "batch_no": fields["batch_no"],
                            "warehouse_category": fields["warehouse_category"],
                            "from_location": "",
                            "to_location": fields["current_location"],
                            "from_status": "",
                            "to_status": fields["inventory_status"],
                            "keeper": fields["keeper"],
                            "remark": fields["remark"],
                        }
                    )
                else:
                    errors.append({"serial_number": serial, "message": "数据库中未找到该序列号；如果是新增入库，请在指令中写明“新增入库/入库”和当前位置。"})
                continue

            expected_material = resolve_material(conn, item["material_name"])
            if item["material_name"] and not material_matches(asset, expected_material):
                warnings.append(
                    {
                        "serial_number": serial,
                        "message": "输入物料名称与数据库记录不完全匹配",
                        "input_material": item["material_name"],
                        "database_material": asset.get("material_name"),
                        "database_model": asset.get("model"),
                    }
                )

            operation = target["operation"]
            current_status = clean(asset.get("inventory_status"))
            if any(keyword in operation for keyword in OUTGOING_KEYWORDS) and current_status not in STORAGE_STATUSES:
                errors.append(
                    {
                        "serial_number": serial,
                        "message": "当前状态不是在库，不能直接出库/借用",
                        "current_status": current_status,
                        "current_location": asset.get("current_location"),
                    }
                )
                continue

            updates.append(
                {
                    "action": "update",
                    "serial_number": serial,
                    "material_name": asset.get("material_name"),
                    "model": asset.get("model"),
                    "from_location": asset.get("current_location"),
                    "to_location": target["target_location"],
                    "from_status": current_status,
                    "to_status": target["target_status"],
                    "keeper": target["keeper"],
                    "remark": clean(payload.get("remark") or payload.get("reason") or asset.get("remark")),
                }
            )

        return {
            "ok": len(errors) == 0,
            "operation": target["operation"],
            "department": target["department"],
            "target_location": target["target_location"],
            "target_status": target["target_status"],
            "total_input": len(items),
            "update_count": len(updates),
            "updates": updates,
            "warnings": warnings,
            "errors": errors,
        }


def preview_operation(payload: dict[str, Any]) -> dict[str, Any]:
    preview = build_preview(payload)
    if preview["updates"] and not preview["errors"]:
        pending = store_pending_operation(payload, preview)
        preview.update(pending)
    return preview


def commit_payload(payload: dict[str, Any]) -> dict[str, Any]:
    preview = build_preview(payload)
    force = bool(payload.get("force"))
    if not payload.get("confirm"):
        return {"ok": False, "committed": False, "message": "正式写入必须提交 confirm=true", "preview": preview}
    if preview["errors"] and not force:
        return {"ok": False, "committed": False, "message": "存在阻断错误，未写入数据库", "preview": preview}

    backup_path = backup_database("confirm_write", prune=False)

    created_at = now_text()
    operation = preview["operation"]
    batch_id = clean(payload.get("pending_id")) or "C" + datetime.now().strftime("%Y%m%d%H%M%S") + uuid.uuid4().hex[:6].upper()
    raw_text = clean(payload.get("raw_text") or payload.get("text"))
    operator = clean(payload.get("operator") or "dify")
    department = clean(payload.get("department") or payload.get("person_or_department") or preview.get("department"))
    reason = clean(payload.get("reason") or payload.get("remark"))

    with connect() as conn:
        for update in preview["updates"]:
            if update["action"] == "create":
                conn.execute(
                    """
                    INSERT INTO assets(
                        serial_number, material_code, material_name, model, supplier, batch_no,
                        warehouse_category, current_location, inventory_status, keeper,
                        last_operated_at, remark, source_row, imported_at, updated_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, ?, ?)
                    """,
                    (
                        update["serial_number"],
                        update.get("material_code"),
                        update["material_name"],
                        update.get("model"),
                        update.get("supplier"),
                        update.get("batch_no"),
                        update.get("warehouse_category"),
                        update["to_location"],
                        update["to_status"],
                        update["keeper"],
                        created_at,
                        update["remark"],
                        created_at,
                        created_at,
                    ),
                )
            else:
                conn.execute(
                    """
                    UPDATE assets
                    SET current_location = ?,
                        inventory_status = ?,
                        keeper = ?,
                        last_operated_at = ?,
                        remark = ?,
                        updated_at = ?
                    WHERE serial_number = ?
                    """,
                    (
                        update["to_location"],
                        update["to_status"],
                        update["keeper"],
                        created_at,
                        update["remark"],
                        created_at,
                        update["serial_number"],
                    ),
                )

            conn.execute(
                """
                INSERT INTO operation_logs(
                    created_at, operation_type, serial_number, material_name,
                    from_location, to_location, from_status, to_status,
                    person_or_department, reason, raw_text, operator, confirmed_by, note
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    created_at,
                    operation,
                    update["serial_number"],
                    update.get("material_name"),
                    update.get("from_location"),
                    update.get("to_location"),
                    update.get("from_status"),
                    update.get("to_status"),
                    department,
                    reason,
                    raw_text,
                    operator,
                    clean(payload.get("confirmed_by") or operator),
                    update.get("remark"),
                ),
            )
        pruned_logs = prune_operation_logs(conn)
        conn.commit()
    prune_backups()
    notification = send_erp_change_notification(
        batch_id=batch_id,
        operation=operation,
        created_at=created_at,
        operator=operator,
        department=department,
        reason=reason,
        raw_text=raw_text,
        updates=preview["updates"],
    )

    return {
        "ok": True,
        "committed": True,
        "committed_at": created_at,
        "batch_id": batch_id,
        "backup": str(backup_path),
        "updated_count": len(preview["updates"]),
        "warnings": preview["warnings"],
        "pruned_logs": pruned_logs,
        "erp_notification": notification,
    }


def commit_updates(payload: dict[str, Any]) -> dict[str, Any]:
    if payload.get("cancel_pending"):
        pending = load_pending_operation(payload)
        if pending is None:
            return {
                "ok": False,
                "committed": False,
                "cancelled": False,
                "message": "没有找到可取消的待确认操作。",
            }
        mark_pending_operation(pending["id"], "cancelled")
        return {
            "ok": True,
            "committed": False,
            "cancelled": True,
            "pending_id": pending["id"],
            "message": "已取消本次待确认写入，数据库没有变化。",
        }

    wants_pending_commit = bool(
        payload.get("commit_pending")
        or clean(payload.get("pending_id"))
        or (payload.get("confirm") and not flatten_items(payload))
    )
    if not wants_pending_commit:
        return commit_payload(payload)

    pending = load_pending_operation(payload)
    if pending is None:
        return {
            "ok": False,
            "committed": False,
            "message": "没有找到待确认的操作。请先发送出库/入库/调拨内容，我会先查库并给出预览。",
        }

    stored_payload = dict(pending["payload"])
    stored_payload["confirm"] = True
    stored_payload["pending_id"] = pending["id"]
    stored_payload["operator"] = clean(payload.get("operator")) or stored_payload.get("operator") or pending["user_key"]
    stored_payload["confirmed_by"] = clean(payload.get("confirmed_by")) or stored_payload["operator"]
    result = commit_payload(stored_payload)
    result["pending_id"] = pending["id"]
    if result.get("committed"):
        mark_pending_operation(pending["id"], "committed")
    return result


def query_assets(payload: dict[str, Any]) -> dict[str, Any]:
    limit = int(payload.get("limit") or 50)
    limit = max(1, min(limit, 300))
    conditions = []
    params: list[Any] = []

    with connect() as conn:
        serial = normalize_serial(payload.get("serial_number"))
        raw_text = clean(payload.get("raw_text") or payload.get("text") or payload.get("query_text"))
        serials = payload.get("serial_numbers") or payload.get("serials")
        if isinstance(serials, str):
            serials = re.split(r"[\s,，;；]+", serials)
        normalized_serials: list[str] = []
        if serial:
            normalized_serials.append(serial)
        if isinstance(serials, list) and serials:
            normalized_serials.extend(normalize_serial(value) for value in serials if normalize_serial(value))
        if not normalized_serials:
            normalized_serials.extend(extract_serials_from_text(raw_text))
        normalized_serials = list(dict.fromkeys(normalized_serials))
        if normalized_serials:
            conditions.append(f"serial_number IN ({','.join(['?'] * len(normalized_serials))})")
            params.extend(normalized_serials)
            limit = max(limit, min(len(normalized_serials), 300))

        # 明确给出序列号时，以序列号为准返回真实记录，避免 LLM 抽取的物料/型号/状态误过滤。
        if not normalized_serials:
            material_name = clean(payload.get("material_name") or payload.get("material"))
            if material_name:
                resolved = resolve_material(conn, material_name)
                material_like = f"%{resolved['standard_material_name']}%"
                conditions.append("(material_name LIKE ? OR model LIKE ?)")
                params.extend([material_like, f"%{material_name}%"])
                if resolved["model_keyword"]:
                    conditions.append("model LIKE ?")
                    params.append(f"%{resolved['model_keyword']}%")

            supplier = clean(payload.get("supplier") or payload.get("vendor"))
            if supplier:
                conditions.append("supplier LIKE ?")
                params.append(f"%{supplier}%")

            model_keyword = clean(
                payload.get("model_keyword")
                or payload.get("model")
                or payload.get("spec")
                or payload.get("specification")
            )
            if model_keyword:
                conditions.append("model LIKE ?")
                params.append(f"%{model_keyword}%")

            status = clean(payload.get("status") or payload.get("inventory_status"))
            if not status and any(keyword in raw_text for keyword in ["还剩", "剩余", "剩多少", "有多少", "库存", "在库"]):
                status = "在库"
            if status:
                conditions.append("inventory_status = ?")
                params.append(status)

            location = clean(payload.get("location") or payload.get("current_location"))
            if location:
                standard_location = resolve_location(conn, location)
                conditions.append("current_location LIKE ?")
                params.append(f"%{standard_location}%")

            warehouse_category = clean(payload.get("warehouse_category") or payload.get("warehouse"))
            if warehouse_category:
                conditions.append("warehouse_category LIKE ?")
                params.append(f"%{warehouse_category}%")

        where_sql = " WHERE " + " AND ".join(conditions) if conditions else ""
        rows = conn.execute(
            f"""
            SELECT serial_number, material_name, model, supplier, warehouse_category,
                   current_location, inventory_status, keeper, last_operated_at, remark
            FROM assets
            {where_sql}
            ORDER BY material_name, serial_number
            LIMIT ?
            """,
            (*params, limit),
        ).fetchall()
        total = conn.execute(f"SELECT COUNT(*) AS count FROM assets {where_sql}", params).fetchone()["count"]

    found_serials = {clean(row["serial_number"]).upper() for row in rows}
    missing_serials = [value for value in normalized_serials if value.upper() not in found_serials]
    return {
        "ok": True,
        "total": total,
        "limit": limit,
        "rows": [row_to_dict(row) for row in rows],
        "requested_serials": normalized_serials,
        "missing_serials": missing_serials,
    }


def query_logs(payload: dict[str, Any]) -> dict[str, Any]:
    limit = int(payload.get("limit") or 50)
    limit = max(1, min(limit, 300))
    conditions = []
    params: list[Any] = []

    with connect() as conn:
        serial = normalize_serial(payload.get("serial_number"))
        raw_text = clean(payload.get("raw_text") or payload.get("text") or payload.get("query_text"))
        serials = payload.get("serial_numbers") or payload.get("serials")
        if isinstance(serials, str):
            serials = re.split(r"[\s,，;；]+", serials)
        normalized_serials: list[str] = []
        if serial:
            normalized_serials.append(serial)
        if isinstance(serials, list):
            normalized_serials.extend(normalize_serial(value) for value in serials if normalize_serial(value))
        if not normalized_serials:
            normalized_serials.extend(extract_serials_from_text(raw_text))
        normalized_serials = list(dict.fromkeys(normalized_serials))
        if normalized_serials:
            conditions.append(f"l.serial_number IN ({','.join(['?'] * len(normalized_serials))})")
            params.extend(normalized_serials)

        # 明确给出序列号时，流水也按序列号优先，避免 LLM 抽错物料/型号导致查不到。
        if not normalized_serials:
            material_name = clean(payload.get("material_name") or payload.get("material"))
            if material_name:
                resolved = resolve_material(conn, material_name)
                material_like = f"%{resolved['standard_material_name']}%"
                conditions.append("(l.material_name LIKE ? OR a.material_name LIKE ? OR a.model LIKE ?)")
                params.extend([material_like, material_like, f"%{material_name}%"])
                if resolved["model_keyword"]:
                    conditions.append("a.model LIKE ?")
                    params.append(f"%{resolved['model_keyword']}%")

            supplier = clean(payload.get("supplier") or payload.get("vendor"))
            if supplier:
                conditions.append("a.supplier LIKE ?")
                params.append(f"%{supplier}%")

            model_keyword = clean(
                payload.get("model_keyword")
                or payload.get("model")
                or payload.get("spec")
                or payload.get("specification")
            )
            if model_keyword:
                conditions.append("a.model LIKE ?")
                params.append(f"%{model_keyword}%")

        operation_type = clean(payload.get("log_operation") or payload.get("operation_filter"))
        if operation_type:
            conditions.append("l.operation_type LIKE ?")
            params.append(f"%{operation_type}%")

        if not normalized_serials:
            person = clean(payload.get("person_or_department") or payload.get("department") or payload.get("keeper"))
            if person:
                conditions.append("l.person_or_department LIKE ?")
                params.append(f"%{person}%")

        date_from = clean(payload.get("date_from") or payload.get("start_date"))
        if date_from:
            conditions.append("l.created_at >= ?")
            params.append(date_from)
        date_to = clean(payload.get("date_to") or payload.get("end_date"))
        if date_to:
            conditions.append("l.created_at <= ?")
            params.append(date_to)

        where_sql = " WHERE " + " AND ".join(conditions) if conditions else ""
        base_sql = f"""
            FROM operation_logs l
            LEFT JOIN assets a ON a.serial_number = l.serial_number
            {where_sql}
        """
        rows = conn.execute(
            f"""
            SELECT l.id, l.created_at, l.operation_type, l.serial_number,
                   COALESCE(l.material_name, a.material_name) AS material_name,
                   a.model, a.supplier,
                   l.from_location, l.to_location, l.from_status, l.to_status,
                   l.person_or_department, l.reason, l.operator, l.confirmed_by, l.note, l.raw_text
            {base_sql}
            ORDER BY l.id DESC
            LIMIT ?
            """,
            (*params, limit),
        ).fetchall()
        total = conn.execute(f"SELECT COUNT(*) AS count {base_sql}", params).fetchone()["count"]

    return {"ok": True, "total": total, "limit": limit, "rows": [row_to_dict(row) for row in rows]}


def _cell(value: Any) -> str:
    text = clean(value)
    return text.replace("|", "/").replace("\n", " ")


def format_query_text(result: dict[str, Any]) -> str:
    if not result.get("ok"):
        return f"查询失败：{result.get('message', '')}"

    rows = result.get("rows") or []
    total = int(result.get("total") or 0)
    limit = int(result.get("limit") or len(rows) or 0)
    lines = [f"查询结果：共 {total} 条。"]

    if not rows:
        return "\n".join(lines + ["没有查到符合条件的库存记录。"])

    location_counts: dict[str, int] = {}
    for row in rows:
        location = _cell(row.get("current_location")) or "未填写"
        location_counts[location] = location_counts.get(location, 0) + 1
    summary = "，".join(f"{location} {count}" for location, count in sorted(location_counts.items()))
    if summary:
        lines.append(f"当前显示记录位置分布：{summary}")
    if total > len(rows):
        lines.append(f"下面显示前 {len(rows)} 条；如需更多，把 limit 调大或导出 Excel。")
    missing_serials = result.get("missing_serials") or []
    if missing_serials:
        lines.append("未找到序列号：" + "，".join(_cell(value) for value in missing_serials))

    headers = ["序列号", "物料名称", "规格型号", "供应商", "仓位", "当前位置", "状态", "备注"]
    lines.append("")
    lines.append("| " + " | ".join(headers) + " |")
    lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
    for row in rows:
        values = [
            row.get("serial_number"),
            row.get("material_name"),
            row.get("model"),
            row.get("supplier"),
            row.get("warehouse_category"),
            row.get("current_location"),
            row.get("inventory_status"),
            row.get("remark"),
        ]
        lines.append("| " + " | ".join(_cell(value) for value in values) + " |")
    return "\n".join(lines)


def format_logs_text(result: dict[str, Any]) -> str:
    if not result.get("ok"):
        return f"流水查询失败：{result.get('message', '')}"

    rows = result.get("rows") or []
    total = int(result.get("total") or 0)
    lines = [f"流水查询结果：共 {total} 条。"]
    if not rows:
        return "\n".join(lines + ["没有查到符合条件的出入库流水。"])
    if total > len(rows):
        lines.append(f"下面显示最近 {len(rows)} 条；如需更多，把 limit 调大。")

    headers = ["ID", "时间", "操作", "序列号", "物料名称", "规格型号", "供应商", "原位置", "新位置", "原状态", "新状态", "部门/人员", "操作人"]
    lines.append("")
    lines.append("| " + " | ".join(headers) + " |")
    lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
    for row in rows:
        values = [
            row.get("id"),
            row.get("created_at"),
            row.get("operation_type"),
            row.get("serial_number"),
            row.get("material_name"),
            row.get("model"),
            row.get("supplier"),
            row.get("from_location"),
            row.get("to_location"),
            row.get("from_status"),
            row.get("to_status"),
            row.get("person_or_department"),
            row.get("operator"),
        ]
        lines.append("| " + " | ".join(_cell(value) for value in values) + " |")
    return "\n".join(lines)


def format_preview_text(result: dict[str, Any]) -> str:
    lines = [
        "已先查询数据库，下面是本次变更预览；当前不会写入数据库。",
        f"操作：{_cell(result.get('operation'))}",
        f"目标位置：{_cell(result.get('target_location')) or '-'}",
        f"目标状态：{_cell(result.get('target_status')) or '-'}",
        f"待更新：{result.get('update_count', 0)} 条",
    ]

    warnings = result.get("warnings") or []
    errors = result.get("errors") or []
    updates = result.get("updates") or []

    if errors:
        lines.append("")
        lines.append("阻断错误：")
        for item in errors:
            serial = _cell(item.get("serial_number"))
            message = _cell(item.get("message"))
            lines.append(f"- {serial}: {message}" if serial else f"- {message}")

    if warnings:
        lines.append("")
        lines.append("提醒：")
        for item in warnings:
            lines.append(f"- {_cell(item.get('serial_number'))}: {_cell(item.get('message'))}")

    if updates:
        lines.append("")
        lines.append("| 序列号 | 物料名称 | 规格型号 | 原位置 | 新位置 | 原状态 | 新状态 |")
        lines.append("| --- | --- | --- | --- | --- | --- | --- |")
        for item in updates:
            lines.append(
                "| "
                + " | ".join(
                    _cell(value)
                    for value in [
                        item.get("serial_number"),
                        item.get("material_name"),
                        item.get("model"),
                        item.get("from_location"),
                        item.get("to_location"),
                        item.get("from_status"),
                        item.get("to_status"),
                    ]
                )
                + " |"
            )

    if errors:
        lines.append("")
        lines.append("存在阻断错误，未生成待确认写入。请修正后重新发送。")
    elif updates:
        lines.append("")
        if result.get("pending_id"):
            lines.append(f"待确认编号：{_cell(result.get('pending_id'))}")
        lines.append("确认无误后，直接回复“确认写入”即可正式写入数据库。")
    else:
        lines.append("")
        lines.append("没有生成可写入的变更。")
    return "\n".join(lines)


def format_commit_text(result: dict[str, Any]) -> str:
    if result.get("cancelled"):
        return f"已取消：{_cell(result.get('message'))}"

    if not result.get("committed"):
        preview = result.get("preview")
        if isinstance(preview, dict):
            return f"{_cell(result.get('message'))}\n\n" + format_preview_text(preview)
        return f"写入失败：{_cell(result.get('message'))}"

    lines = [
        f"写入完成：{result.get('updated_count', 0)} 条。",
        f"写入时间：{_cell(result.get('committed_at'))}",
        f"变更批次：{_cell(result.get('batch_id'))}",
        "已自动备份数据库。",
    ]
    notification = result.get("erp_notification") or {}
    if notification.get("enabled"):
        if notification.get("sent"):
            lines.append("ERP 群推送：已发送。")
        elif notification.get("status") == "dry_run":
            lines.append("ERP 群推送：测试模式，未实际发送。")
        else:
            lines.append(f"ERP 群推送：失败，{_cell(notification.get('message') or notification.get('response') or notification.get('status'))}")
    warnings = result.get("warnings") or []
    if warnings:
        lines.append("")
        lines.append("提醒：")
        for item in warnings:
            lines.append(f"- {_cell(item.get('serial_number'))}: {_cell(item.get('message'))}")
    return "\n".join(lines)


def excel_col_name(index: int) -> str:
    name = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def xlsx_text(value: Any) -> str:
    text = clean(value)
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)


def worksheet_xml(headers: list[str], rows: list[list[Any]]) -> str:
    all_rows = [headers] + rows
    max_row = max(1, len(all_rows))
    max_col = max(1, len(headers))
    dimension = f"A1:{excel_col_name(max_col)}{max_row}"
    xml_parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        f'<dimension ref="{dimension}"/>',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews>',
        '<sheetData>',
    ]
    for row_idx, row in enumerate(all_rows, start=1):
        xml_parts.append(f'<row r="{row_idx}">')
        for col_idx, value in enumerate(row, start=1):
            cell = f"{excel_col_name(col_idx)}{row_idx}"
            text = xml_escape(xlsx_text(value))
            style = ' s="1"' if row_idx == 1 else ""
            xml_parts.append(f'<c r="{cell}" t="inlineStr"{style}><is><t xml:space="preserve">{text}</t></is></c>')
        xml_parts.append("</row>")
    xml_parts.extend(["</sheetData>", "</worksheet>"])
    return "".join(xml_parts)


def write_xlsx(path: Path, sheets: list[tuple[str, list[str], list[list[Any]]]]) -> None:
    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for idx in range(1, len(sheets) + 1):
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    content_types.append("</Types>")

    workbook_sheets = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
        "<sheets>",
    ]
    workbook_rels = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    ]
    for idx, (sheet_name, _, _) in enumerate(sheets, start=1):
        safe_name = xml_escape(sheet_name[:31])
        workbook_sheets.append(f'<sheet name="{safe_name}" sheetId="{idx}" r:id="rId{idx}"/>')
        workbook_rels.append(
            f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
        )
    styles_rid = len(sheets) + 1
    workbook_rels.append(
        f'<Relationship Id="rId{styles_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    )
    workbook_sheets.extend(["</sheets>", "</workbook>"])
    workbook_rels.append("</Relationships>")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
        "</styleSheet>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", "".join(content_types))
        archive.writestr("_rels/.rels", root_rels)
        archive.writestr("xl/workbook.xml", "".join(workbook_sheets))
        archive.writestr("xl/_rels/workbook.xml.rels", "".join(workbook_rels))
        archive.writestr("xl/styles.xml", styles)
        for idx, (_, headers, rows) in enumerate(sheets, start=1):
            archive.writestr(f"xl/worksheets/sheet{idx}.xml", worksheet_xml(headers, rows))


def export_assets() -> dict[str, Any]:
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    export_path = EXPORT_DIR / f"assets_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    with connect() as conn, export_path.open("w", encoding="utf-8-sig", newline="") as f:
        rows = conn.execute(
            """
            SELECT serial_number AS 序列号,
                   material_code AS 物料编码,
                   material_name AS 物料名称,
                   model AS 规格型号,
                   supplier AS 供应商,
                   batch_no AS 批号,
                   warehouse_category AS 仓位,
                   current_location AS 当前位置,
                   inventory_status AS 库存状态,
                   keeper AS 保管人,
                   last_operated_at AS 最后操作时间,
                   remark AS 备注
            FROM assets
            ORDER BY material_name, serial_number
            """
        ).fetchall()
        writer = csv.writer(f)
        writer.writerow(rows[0].keys() if rows else ["序列号"])
        for row in rows:
            writer.writerow([row[key] for key in row.keys()])
    return {"ok": True, "path": str(export_path), "count": len(rows)}


def export_inventory_workbook() -> dict[str, Any]:
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    export_path = EXPORT_DIR / f"storeroom_inventory_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    with connect() as conn:
        asset_rows = conn.execute(
            """
            SELECT serial_number AS 序列号,
                   material_code AS 物料编码,
                   material_name AS 物料名称,
                   model AS 规格型号,
                   supplier AS 供应商,
                   batch_no AS 批号,
                   warehouse_category AS 仓位,
                   current_location AS 当前位置,
                   inventory_status AS 库存状态,
                   keeper AS 保管人,
                   last_operated_at AS 最后操作时间,
                   remark AS 备注
            FROM assets
            ORDER BY material_name, model, serial_number
            """
        ).fetchall()
        log_rows = conn.execute(
            """
            SELECT l.id AS 流水ID,
                   l.created_at AS 操作时间,
                   l.operation_type AS 操作类型,
                   l.serial_number AS 序列号,
                   COALESCE(l.material_name, a.material_name) AS 物料名称,
                   a.model AS 规格型号,
                   a.supplier AS 供应商,
                   l.from_location AS 原位置,
                   l.to_location AS 新位置,
                   l.from_status AS 原状态,
                   l.to_status AS 新状态,
                   l.person_or_department AS 部门或人员,
                   l.reason AS 原因,
                   l.operator AS 操作人,
                   l.confirmed_by AS 确认人,
                   l.note AS 备注,
                   l.raw_text AS 原始指令
            FROM operation_logs l
            LEFT JOIN assets a ON a.serial_number = l.serial_number
            ORDER BY l.id DESC
            """
        ).fetchall()

    asset_headers = list(asset_rows[0].keys()) if asset_rows else ["序列号"]
    log_headers = list(log_rows[0].keys()) if log_rows else [
        "流水ID", "操作时间", "操作类型", "序列号", "物料名称", "规格型号", "供应商",
        "原位置", "新位置", "原状态", "新状态", "部门或人员", "原因", "操作人", "确认人", "备注", "原始指令",
    ]
    write_xlsx(
        export_path,
        [
            ("库存清单", asset_headers, [[row[key] for key in asset_headers] for row in asset_rows]),
            ("流水记录", log_headers, [[row[key] for key in log_headers] for row in log_rows]),
        ],
    )
    download_url = f"{PUBLIC_BASE_URL}/download/{export_path.name}"
    return {
        "ok": True,
        "path": str(export_path),
        "filename": export_path.name,
        "download_url": download_url,
        "asset_count": len(asset_rows),
        "log_count": len(log_rows),
        "sheets": ["库存清单", "流水记录"],
    }


def format_export_text(result: dict[str, Any]) -> str:
    if not result.get("ok"):
        return f"导出失败：{_cell(result.get('message'))}"
    return "\n".join(
        [
            "已根据实时库存数据库生成 Excel 文件。",
            f"文件名：{_cell(result.get('filename'))}",
            f"库存清单：{result.get('asset_count', 0)} 条",
            f"流水记录：{result.get('log_count', 0)} 条",
            f"下载链接：{_cell(result.get('download_url'))}",
        ]
    )


def h(value: Any) -> str:
    return html_lib.escape(clean(value), quote=True)


def admin_link(path: str, token: str) -> str:
    separator = "&" if "?" in path else "?"
    return f"{path}{separator}token={h(token)}"


def file_size_text(path: Path) -> str:
    size = path.stat().st_size
    if size >= 1024 * 1024:
        return f"{size / 1024 / 1024:.1f} MB"
    if size >= 1024:
        return f"{size / 1024:.1f} KB"
    return f"{size} B"


def render_layout(title: str, token: str, body: str) -> str:
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{h(title)}</title>
  <style>
    body {{ margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif; color: #17202a; background: #f6f7f9; }}
    header {{ background: #1f2937; color: #fff; padding: 18px 28px; }}
    main {{ max-width: 1180px; margin: 0 auto; padding: 24px; }}
    nav {{ display: flex; gap: 10px; flex-wrap: wrap; margin-top: 12px; }}
    nav a, button, .button {{ display: inline-block; border: 1px solid #2563eb; background: #2563eb; color: #fff; border-radius: 6px; padding: 8px 12px; text-decoration: none; cursor: pointer; font-size: 14px; }}
    button.secondary, .button.secondary {{ background: #fff; color: #1f2937; border-color: #cbd5e1; }}
    button.danger {{ background: #dc2626; border-color: #dc2626; }}
    button:disabled {{ background: #94a3b8; border-color: #94a3b8; cursor: not-allowed; }}
    section {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 8px; padding: 18px; margin-bottom: 18px; }}
    h1 {{ margin: 0; font-size: 22px; }}
    h2 {{ margin: 0 0 12px; font-size: 18px; }}
    h3 {{ margin: 18px 0 8px; font-size: 15px; }}
    p {{ line-height: 1.6; }}
    code {{ background: #f1f5f9; border-radius: 4px; padding: 2px 4px; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 10px; background: #fff; }}
    th, td {{ border: 1px solid #e5e7eb; padding: 8px; text-align: left; vertical-align: top; font-size: 13px; }}
    th {{ background: #f8fafc; font-weight: 600; }}
    .muted {{ color: #64748b; }}
    .warn {{ color: #b45309; }}
    .error {{ color: #b91c1c; }}
    .ok {{ color: #15803d; }}
    .grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 12px; }}
    .metric {{ border: 1px solid #e5e7eb; border-radius: 6px; padding: 12px; }}
    .metric strong {{ display: block; font-size: 22px; margin-top: 4px; }}
    input[type="file"] {{ display: block; margin: 10px 0 14px; }}
    label {{ display: block; margin: 10px 0; }}
  </style>
</head>
<body>
  <header>
    <h1>北京库房库存管理</h1>
    <nav>
      <a href="{admin_link('/admin', token)}">导入/导出</a>
      <a href="{admin_link('/admin/backups', token)}">备份恢复</a>
    </nav>
  </header>
  <main>
    {body}
  </main>
</body>
</html>"""


def render_admin_home(token: str) -> str:
    headers = "、".join(f"<code>{h(header)}</code>" for header in IMPORT_TEMPLATE_HEADERS)
    body = f"""
<section id="import">
  <h2>导入新盘点表</h2>
  <p>新文件请只保留一个 sheet，首行作为表头。必需表头是 <code>序列号</code>；推荐标准表头为：{headers}。</p>
  <p class="muted">导入时以新盘点表为准覆盖主库存。缺少序列号的行会跳过并在预览中列出；重复序列号会阻止导入，需要人工修改后重新上传。流水不会清空，只保留最近一年。</p>
  <form method="post" action="{admin_link('/admin/import-preview', token)}" enctype="multipart/form-data">
    <input type="file" name="file" accept=".xlsx" required>
    <button type="submit">上传并预览</button>
  </form>
</section>
<section id="export">
  <h2>导出当前库存</h2>
  <p class="muted">导出实时数据库中的库存清单和流水记录，生成一个 Excel 文件，两个 sheet 分别为库存清单和流水记录。</p>
  <a class="button" href="{admin_link('/admin/export', token)}">导出 Excel</a>
</section>
<section id="backups">
  <h2>备份恢复</h2>
  <p class="muted">每次确认写入、导入、恢复前都会备份数据库。系统只保留最近 {BACKUP_KEEP_COUNT} 个备份。</p>
  <a class="button secondary" href="{admin_link('/admin/backups', token)}">查看可恢复备份</a>
</section>
"""
    return render_layout("北京库房库存管理", token, body)


def render_list(items: list[dict[str, Any]], columns: list[tuple[str, str]], empty_text: str) -> str:
    if not items:
        return f"<p class=\"muted\">{h(empty_text)}</p>"
    rows = []
    for item in items:
        rows.append("<tr>" + "".join(f"<td>{h(item.get(key))}</td>" for key, _ in columns) + "</tr>")
    header = "".join(f"<th>{h(label)}</th>" for _, label in columns)
    return f"<table><thead><tr>{header}</tr></thead><tbody>{''.join(rows)}</tbody></table>"


def render_import_preview_page(preview: dict[str, Any], token: str) -> str:
    summary = preview["summary"]
    status_counts = "".join(
        f"<tr><td>{h(status)}</td><td>{count}</td></tr>"
        for status, count in sorted(summary.get("status_counts", {}).items())
    )
    locations = "".join(
        f"<tr><td>{h(location)}</td><td>{count}</td></tr>"
        for location, count in summary.get("top_locations", [])
    )
    issues_html = render_list(preview.get("issues", []), [("message", "问题")], "没有阻断问题")
    warnings_html = render_list(preview.get("warnings", []), [("message", "提醒")], "没有提醒")
    missing_html = render_list(
        preview.get("skipped_missing_serial", []),
        [("row", "行号"), ("sample", "行内容")],
        "没有缺失序列号的非空行",
    )
    duplicate_html = render_list(
        preview.get("duplicates", []),
        [("serial_number", "重复序列号"), ("first_row", "首次出现行"), ("row", "重复行")],
        "没有重复序列号",
    )
    changed_html = render_list(
        summary.get("changed_samples", []),
        [
            ("serial_number", "序列号"),
            ("material_name", "物料名称"),
            ("old_location", "旧位置"),
            ("new_location", "新位置"),
            ("old_status", "旧状态"),
            ("new_status", "新状态"),
        ],
        "没有变更样例",
    )
    removed_html = render_list(
        summary.get("removed_samples", []),
        [("serial_number", "序列号"), ("material_name", "物料名称"), ("current_location", "旧位置"), ("inventory_status", "旧状态")],
        "没有将被移除的旧库存样例",
    )
    can_import = bool(preview.get("can_import"))
    confirm_form = ""
    if can_import:
        confirm_form = f"""
<form method="post" action="{admin_link('/admin/import-confirm', token)}">
  <input type="hidden" name="preview_id" value="{h(preview['preview_id'])}">
  <label><input type="checkbox" name="reviewed" value="yes" required> 我已人工审核预览结果，确认用该 Excel 覆盖主库存数据库</label>
  <button type="submit" class="danger">确认导入并覆盖主库存</button>
</form>
"""
    else:
        confirm_form = "<p class=\"error\">当前预览不能导入。请先处理阻断问题，尤其是重复序列号，然后重新上传。</p>"

    body = f"""
<section>
  <h2>导入预览</h2>
  <p>文件：<code>{h(preview.get('filename'))}</code>；读取 sheet：<code>{h(preview.get('sheet_name'))}</code>；预览 ID：<code>{h(preview.get('preview_id'))}</code></p>
  <div class="grid">
    <div class="metric">旧库存条数<strong>{summary.get('current_count', 0)}</strong></div>
    <div class="metric">新库存条数<strong>{summary.get('new_count', 0)}</strong></div>
    <div class="metric">新增<strong>{summary.get('added_count', 0)}</strong></div>
    <div class="metric">移除<strong>{summary.get('removed_count', 0)}</strong></div>
    <div class="metric">字段变更<strong>{summary.get('changed_count', 0)}</strong></div>
    <div class="metric">缺序列号跳过<strong>{preview.get('skipped_missing_serial_count', 0)}</strong></div>
    <div class="metric">重复序列号<strong>{preview.get('duplicate_count', 0)}</strong></div>
  </div>
  {confirm_form}
</section>
<section>
  <h2>问题和提醒</h2>
  <h3>阻断问题</h3>{issues_html}
  <h3>重复序列号</h3>{duplicate_html}
  <h3>缺失序列号但已跳过</h3>{missing_html}
  <h3>提醒</h3>{warnings_html}
</section>
<section>
  <h2>变更样例</h2>
  <h3>字段变化</h3>{changed_html}
  <h3>旧库存存在但新表不存在，将按新表移除</h3>{removed_html}
</section>
<section>
  <h2>新库存分布</h2>
  <div class="grid">
    <div><h3>状态</h3><table><tbody>{status_counts or '<tr><td class="muted">无数据</td></tr>'}</tbody></table></div>
    <div><h3>位置 Top 20</h3><table><tbody>{locations or '<tr><td class="muted">无数据</td></tr>'}</tbody></table></div>
  </div>
</section>
"""
    return render_layout("导入预览", token, body)


def render_import_result_page(result: dict[str, Any], token: str) -> str:
    if not result.get("ok"):
        body = f"<section><h2>导入失败</h2><p class=\"error\">{h(result.get('message'))}</p></section>"
        return render_layout("导入失败", token, body)
    summary = result.get("summary", {})
    body = f"""
<section>
  <h2>导入完成</h2>
  <p class="ok">已覆盖主库存数据库。</p>
  <table>
    <tbody>
      <tr><th>导入条数</th><td>{result.get('imported_count', 0)}</td></tr>
      <tr><th>导入时间</th><td>{h(result.get('committed_at'))}</td></tr>
      <tr><th>导入前备份</th><td><code>{h(result.get('backup'))}</code></td></tr>
      <tr><th>清理一年以前流水</th><td>{result.get('pruned_logs', 0)} 条</td></tr>
      <tr><th>新增/移除/变更</th><td>{summary.get('added_count', 0)} / {summary.get('removed_count', 0)} / {summary.get('changed_count', 0)}</td></tr>
    </tbody>
  </table>
  <p><a class="button secondary" href="{admin_link('/admin', token)}">返回管理页</a></p>
</section>
"""
    return render_layout("导入完成", token, body)


def render_backups_page(token: str) -> str:
    prune_backups()
    rows = []
    for path in list_backup_files():
        mtime = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        rows.append(
            f"""<tr>
  <td><code>{h(path.name)}</code></td>
  <td>{h(mtime)}</td>
  <td>{h(file_size_text(path))}</td>
  <td>
    <form method="post" action="{admin_link('/admin/restore', token)}">
      <input type="hidden" name="backup_name" value="{h(path.name)}">
      <label><input type="checkbox" name="restore_confirm" value="yes" required> 确认恢复</label>
      <button type="submit" class="danger">恢复此备份</button>
    </form>
  </td>
</tr>"""
        )
    table = (
        "<table><thead><tr><th>备份文件</th><th>备份时间</th><th>大小</th><th>操作</th></tr></thead>"
        f"<tbody>{''.join(rows)}</tbody></table>"
        if rows
        else "<p class=\"muted\">当前没有可恢复备份。</p>"
    )
    body = f"""
<section>
  <h2>备份恢复</h2>
  <p class="muted">恢复会先备份当前数据库，再用所选备份覆盖当前数据库。恢复后仍只保留最近 {BACKUP_KEEP_COUNT} 个备份。</p>
  {table}
</section>
"""
    return render_layout("备份恢复", token, body)


def render_restore_result_page(result: dict[str, Any], token: str) -> str:
    if not result.get("ok"):
        body = f"<section><h2>恢复失败</h2><p class=\"error\">{h(result.get('message'))}</p></section>"
        return render_layout("恢复失败", token, body)
    body = f"""
<section>
  <h2>恢复完成</h2>
  <p class="ok">数据库已恢复到所选备份。</p>
  <table>
    <tbody>
      <tr><th>恢复来源</th><td><code>{h(result.get('restored_from'))}</code></td></tr>
      <tr><th>恢复时间</th><td>{h(result.get('restored_at'))}</td></tr>
      <tr><th>恢复前当前库备份</th><td><code>{h(result.get('current_backup'))}</code></td></tr>
      <tr><th>清理一年以前流水</th><td>{result.get('pruned_logs', 0)} 条</td></tr>
    </tbody>
  </table>
  <p><a class="button secondary" href="{admin_link('/admin/backups', token)}">返回备份清单</a></p>
</section>
"""
    return render_layout("恢复完成", token, body)


def db_counts() -> dict[str, int]:
    with connect() as conn:
        return {
            "assets": conn.execute("SELECT COUNT(*) FROM assets").fetchone()[0],
            "operation_logs": conn.execute("SELECT COUNT(*) FROM operation_logs").fetchone()[0],
            "location_aliases": conn.execute("SELECT COUNT(*) FROM location_aliases").fetchone()[0],
            "material_aliases": conn.execute("SELECT COUNT(*) FROM material_aliases").fetchone()[0],
            "pending_operations": conn.execute(
                "SELECT COUNT(*) FROM pending_operations WHERE status = 'pending'"
            ).fetchone()[0],
        }


class Handler(BaseHTTPRequestHandler):
    server_version = "StoreroomInventoryAPI/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        print(f"{now_text()} {self.client_address[0]} {format % args}", flush=True)

    def read_json(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        body = self.rfile.read(length)
        if not body:
            return {}
        return json.loads(body.decode("utf-8"))

    def write_json(self, data: dict[str, Any], status: int = 200) -> None:
        body = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def write_text(self, text: str, status: int = 200) -> None:
        body = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def write_html(self, html: str, status: int = 200) -> None:
        body = html.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def write_file(self, path: Path) -> None:
        resolved = path.resolve()
        export_root = EXPORT_DIR.resolve()
        if not str(resolved).startswith(str(export_root)) or not resolved.exists() or not resolved.is_file():
            self.write_json({"ok": False, "message": "file not found"}, HTTPStatus.NOT_FOUND)
            return
        body = resolved.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Content-Disposition", f'attachment; filename="{resolved.name}"')
        self.end_headers()
        self.wfile.write(body)

    def require_admin(self, query_params: dict[str, list[str]]) -> tuple[bool, str]:
        token = query_params.get("token", [""])[-1]
        ok, message = verify_admin_token(token)
        if not ok:
            self.write_html(render_layout("链接无效", token, f"<section><h2>链接无效</h2><p class=\"error\">{h(message)}</p></section>"), HTTPStatus.FORBIDDEN)
            return False, token

        auth = self.headers.get("Authorization", "")
        if not auth.startswith("Basic "):
            self.send_response(HTTPStatus.UNAUTHORIZED)
            self.send_header("WWW-Authenticate", 'Basic realm="Storeroom Admin"')
            self.send_header("Content-Length", "0")
            self.end_headers()
            return False, token
        try:
            decoded = base64.b64decode(auth.removeprefix("Basic ").strip()).decode("utf-8")
            username, password = decoded.split(":", 1)
        except Exception:
            username, password = "", ""
        if not (hmac.compare_digest(username, ADMIN_USER) and hmac.compare_digest(password, ADMIN_PASSWORD)):
            self.send_response(HTTPStatus.UNAUTHORIZED)
            self.send_header("WWW-Authenticate", 'Basic realm="Storeroom Admin"')
            self.send_header("Content-Length", "0")
            self.end_headers()
            return False, token
        return True, token

    def read_urlencoded_form(self) -> dict[str, str]:
        length = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(length) if length > 0 else b""
        parsed = parse_qs(body.decode("utf-8"), keep_blank_values=True)
        return {key: values[-1] for key, values in parsed.items()}

    def read_upload_file(self) -> tuple[Path, str]:
        content_type = self.headers.get("Content-Type", "")
        content_length = int(self.headers.get("Content-Length") or 0)
        if content_length <= 0:
            raise ValueError("没有收到上传文件")
        if content_length > MAX_UPLOAD_BYTES:
            raise ValueError("上传文件过大，请控制在 20MB 以内")
        if not content_type.lower().startswith("multipart/form-data"):
            raise ValueError("请使用表单上传 .xlsx 文件")

        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": content_type,
                "CONTENT_LENGTH": str(content_length),
            },
            keep_blank_values=True,
        )
        if "file" not in form:
            raise ValueError("没有找到上传字段 file")
        file_field = form["file"]
        if isinstance(file_field, list):
            file_field = file_field[0]
        filename = Path(file_field.filename or "").name
        if not filename:
            raise ValueError("上传文件名为空")
        if not filename.lower().endswith(".xlsx"):
            raise ValueError("当前只支持 .xlsx 文件")

        UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
        safe_filename = re.sub(r"[^A-Za-z0-9_.\-\u4e00-\u9fff]+", "_", filename)
        upload_path = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{safe_filename}"
        with upload_path.open("wb") as target:
            shutil.copyfileobj(file_field.file, target)
        return upload_path, filename

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        query_params = parse_qs(parsed.query)
        text_format = query_params.get("format", [""])[-1] == "text"
        try:
            if parsed.path == "/health":
                self.write_json({"ok": True, "db": str(DB_PATH), "counts": db_counts()})
            elif parsed.path == "/admin":
                ok, token = self.require_admin(query_params)
                if ok:
                    self.write_html(render_admin_home(token))
            elif parsed.path == "/admin/export":
                ok, token = self.require_admin(query_params)
                if ok:
                    result = export_inventory_workbook()
                    self.write_file(Path(result["path"]))
            elif parsed.path == "/admin/backups":
                ok, token = self.require_admin(query_params)
                if ok:
                    self.write_html(render_backups_page(token))
            elif parsed.path.startswith("/download/"):
                filename = Path(unquote(parsed.path.removeprefix("/download/"))).name
                self.write_file(EXPORT_DIR / filename)
            elif parsed.path == "/export":
                if query_params.get("format", [""])[-1] == "xlsx":
                    self.write_json(export_inventory_workbook())
                else:
                    self.write_json(export_assets())
            elif parsed.path in {"/export-xlsx", "/export_xlsx"}:
                result = export_inventory_workbook()
                self.write_text(format_export_text(result)) if text_format else self.write_json(result)
            elif parsed.path == "/query":
                query = {key: values[-1] for key, values in query_params.items() if key != "format"}
                if wants_admin_query(query):
                    result = admin_link_result()
                    self.write_text(format_admin_link_text(result)) if text_format else self.write_json(result)
                elif wants_export_query(query):
                    result = export_inventory_workbook()
                    self.write_text(format_export_text(result)) if text_format else self.write_json(result)
                elif wants_log_query(query):
                    result = query_logs(query)
                    self.write_text(format_logs_text(result)) if text_format else self.write_json(result)
                else:
                    result = query_assets(query)
                    self.write_text(format_query_text(result)) if text_format else self.write_json(result)
            elif parsed.path == "/logs":
                query = {key: values[-1] for key, values in query_params.items() if key != "format"}
                result = query_logs(query)
                self.write_text(format_logs_text(result)) if text_format else self.write_json(result)
            else:
                self.write_json({"ok": False, "message": "not found"}, HTTPStatus.NOT_FOUND)
        except Exception as exc:
            if text_format:
                self.write_text(f"请求失败：{exc}", HTTPStatus.INTERNAL_SERVER_ERROR)
            else:
                self.write_json({"ok": False, "message": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        query_params = parse_qs(parsed.query)
        text_format = query_params.get("format", [""])[-1] == "text"
        try:
            if parsed.path == "/admin/import-preview":
                ok, token = self.require_admin(query_params)
                if ok:
                    upload_path, filename = self.read_upload_file()
                    preview = build_import_preview(upload_path, filename)
                    self.write_html(render_import_preview_page(preview, token))
                return
            if parsed.path == "/admin/import-confirm":
                ok, token = self.require_admin(query_params)
                if ok:
                    form = self.read_urlencoded_form()
                    if form.get("reviewed") != "yes":
                        self.write_html(render_layout("需要审核确认", token, "<section><h2>需要审核确认</h2><p class=\"error\">请先勾选人工审核确认。</p></section>"), HTTPStatus.BAD_REQUEST)
                    else:
                        result = confirm_import_preview(form.get("preview_id", ""), ADMIN_USER)
                        self.write_html(render_import_result_page(result, token), HTTPStatus.OK if result.get("ok") else HTTPStatus.BAD_REQUEST)
                return
            if parsed.path == "/admin/restore":
                ok, token = self.require_admin(query_params)
                if ok:
                    form = self.read_urlencoded_form()
                    if form.get("restore_confirm") != "yes":
                        self.write_html(render_layout("需要恢复确认", token, "<section><h2>需要恢复确认</h2><p class=\"error\">请先勾选确认恢复。</p></section>"), HTTPStatus.BAD_REQUEST)
                    else:
                        result = restore_backup(form.get("backup_name", ""), ADMIN_USER)
                        self.write_html(render_restore_result_page(result, token), HTTPStatus.OK if result.get("ok") else HTTPStatus.BAD_REQUEST)
                return

            payload = self.read_json()
            if parsed.path == "/query":
                if wants_admin_query(payload):
                    result = admin_link_result()
                    self.write_text(format_admin_link_text(result)) if text_format else self.write_json(result)
                elif wants_export_query(payload):
                    result = export_inventory_workbook()
                    self.write_text(format_export_text(result)) if text_format else self.write_json(result)
                elif wants_log_query(payload):
                    result = query_logs(payload)
                    self.write_text(format_logs_text(result)) if text_format else self.write_json(result)
                else:
                    result = query_assets(payload)
                    self.write_text(format_query_text(result)) if text_format else self.write_json(result)
            elif parsed.path == "/logs":
                result = query_logs(payload)
                self.write_text(format_logs_text(result)) if text_format else self.write_json(result)
            elif parsed.path == "/preview":
                result = preview_operation(payload)
                self.write_text(format_preview_text(result)) if text_format else self.write_json(result)
            elif parsed.path == "/commit":
                result = commit_updates(payload)
                self.write_text(format_commit_text(result)) if text_format else self.write_json(result)
            else:
                self.write_json({"ok": False, "message": "not found"}, HTTPStatus.NOT_FOUND)
        except json.JSONDecodeError:
            if text_format:
                self.write_text("请求失败：invalid json", HTTPStatus.BAD_REQUEST)
            else:
                self.write_json({"ok": False, "message": "invalid json"}, HTTPStatus.BAD_REQUEST)
        except Exception as exc:
            if text_format:
                self.write_text(f"请求失败：{exc}", HTTPStatus.INTERNAL_SERVER_ERROR)
            else:
                self.write_json({"ok": False, "message": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--host", default="0.0.0.0")
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()

    if not DB_PATH.exists():
        raise SystemExit(f"database not found: {DB_PATH}")

    ensure_runtime_tables()
    httpd = ThreadingHTTPServer((args.host, args.port), Handler)
    print(f"{now_text()} listening on http://{args.host}:{args.port}", flush=True)
    httpd.serve_forever()


if __name__ == "__main__":
    main()
