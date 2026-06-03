#!/usr/bin/env python3
from __future__ import annotations

import os
import sqlite3
from datetime import datetime
from pathlib import Path


DB_PATH = Path(os.environ.get("STOREROOM_DB_PATH", "/data/storeroom.db"))


def now_text() -> str:
    return datetime.now().replace(microsecond=0).isoformat()


def compact_alias(text: str) -> str:
    import re

    return re.sub(r"[\s（）()【】\[\]_.·,，;；:/\\-]+", "", (text or "").strip()).lower()


def main() -> None:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS assets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                serial_number TEXT NOT NULL UNIQUE,
                material_code TEXT,
                material_name TEXT,
                model TEXT,
                supplier TEXT,
                batch_no TEXT,
                warehouse_category TEXT,
                current_location TEXT,
                inventory_status TEXT NOT NULL DEFAULT '未知',
                keeper TEXT,
                last_operated_at TEXT,
                remark TEXT,
                source_row INTEGER,
                imported_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_assets_material ON assets(material_name, model, supplier)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_assets_location ON assets(current_location, inventory_status)")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS operation_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                operation_type TEXT NOT NULL,
                serial_number TEXT,
                material_name TEXT,
                from_location TEXT,
                to_location TEXT,
                from_status TEXT,
                to_status TEXT,
                person_or_department TEXT,
                reason TEXT,
                raw_text TEXT,
                operator TEXT,
                confirmed_by TEXT,
                note TEXT
            )
            """
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_operation_logs_serial ON operation_logs(serial_number, created_at)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_operation_logs_created ON operation_logs(created_at)")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS location_aliases (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                alias TEXT NOT NULL,
                normalized_alias TEXT NOT NULL,
                standard_location TEXT NOT NULL,
                location_type TEXT,
                source TEXT,
                note TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS material_aliases (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                alias TEXT NOT NULL,
                normalized_alias TEXT NOT NULL,
                standard_material_name TEXT NOT NULL,
                model_keyword TEXT,
                sample_count INTEGER NOT NULL DEFAULT 0,
                source TEXT,
                note TEXT
            )
            """
        )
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

        seed_locations = ["库房", "凤凰", "凤凰会议室", "小库房", "行业部库房", "已发货"]
        for location in seed_locations:
            conn.execute(
                """
                INSERT INTO location_aliases(alias, normalized_alias, standard_location, source)
                SELECT ?, ?, ?, 'seed'
                WHERE NOT EXISTS (SELECT 1 FROM location_aliases WHERE normalized_alias = ?)
                """,
                (location, compact_alias(location), location, compact_alias(location)),
            )
        seed_materials = [
            ("万兆光板卡", "光扩展卡", "万兆"),
            ("千兆光板卡", "光扩展卡", "千兆"),
            ("万兆光模块", "光模块", "万兆"),
        ]
        for alias, name, keyword in seed_materials:
            conn.execute(
                """
                INSERT INTO material_aliases(alias, normalized_alias, standard_material_name, model_keyword, source)
                SELECT ?, ?, ?, ?, 'seed'
                WHERE NOT EXISTS (SELECT 1 FROM material_aliases WHERE normalized_alias = ?)
                """,
                (alias, compact_alias(alias), name, keyword, compact_alias(alias)),
            )
        conn.commit()
    print(f"initialized database: {DB_PATH}")


if __name__ == "__main__":
    main()
