# -*- coding: utf-8 -*-
"""SQLite 本地文件库：元数据 CRUD。"""

from __future__ import annotations

import sqlite3
from datetime import datetime
from pathlib import Path
from typing import List, Optional


class LocalDB:
    """管理上传文件的元数据（实体文件存于 FILES_DIR）。"""

    def __init__(self, db_path: Path) -> None:
        self.db_path = db_path
        self._init_db()

    def _conn(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._conn() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS files (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    original_name TEXT NOT NULL,
                    stored_path TEXT NOT NULL,
                    ext TEXT,
                    description TEXT DEFAULT '',
                    uploaded_at TEXT NOT NULL
                )
                """
            )
            conn.commit()

    def add_file(
        self, original_name: str, stored_path: str, ext: str, description: str
    ) -> int:
        with self._conn() as conn:
            cur = conn.execute(
                """
                INSERT INTO files (original_name, stored_path, ext, description, uploaded_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                (
                    original_name,
                    stored_path,
                    ext,
                    description,
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def list_files(self) -> List[sqlite3.Row]:
        with self._conn() as conn:
            cur = conn.execute("SELECT * FROM files ORDER BY id DESC")
            return cur.fetchall()

    def get_file(self, file_id: int) -> Optional[sqlite3.Row]:
        with self._conn() as conn:
            cur = conn.execute("SELECT * FROM files WHERE id = ?", (file_id,))
            return cur.fetchone()

    def update_description(self, file_id: int, description: str) -> None:
        with self._conn() as conn:
            conn.execute(
                "UPDATE files SET description = ? WHERE id = ?",
                (description, file_id),
            )
            conn.commit()
