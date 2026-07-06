import sqlite3
import hashlib
from typing import Optional, Dict, Any
from pathlib import Path
from datetime import datetime

class PstDatabase:
    def __init__(self, db_path: str = "history.db"):
        self.db_path = db_path
        self._init_db()

    def _init_db(self):
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            # ProcessedItems 테이블: 개별 메일 처리 이력 및 중복 체크용
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS ProcessedItems (
                    item_hash TEXT PRIMARY KEY,
                    entry_id TEXT,
                    subject TEXT,
                    received_time TEXT,
                    target_pst TEXT,
                    target_folder TEXT,
                    attachment_count INTEGER,
                    attachment_size_mb REAL,
                    processed_at TEXT
                )
            ''')
            # SessionLogs 테이블: 중단된 폴더 진행 이력 등
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS SessionLogs (
                    session_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    start_time TEXT,
                    last_processed_folder TEXT,
                    status TEXT
                )
            ''')
            conn.commit()

    def _generate_hash(self, entry_id: str, subject: str, received_time: str) -> str:
        """EntryID가 변경될 수 있으므로, Subject와 ReceivedTime을 결합해 해시 생성"""
        raw_str = f"{entry_id}_{subject}_{received_time}"
        return hashlib.sha256(raw_str.encode('utf-8', errors='ignore')).hexdigest()

    def is_processed(self, entry_id: str, subject: str, received_time: str) -> bool:
        item_hash = self._generate_hash(entry_id, subject, received_time)
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute('SELECT 1 FROM ProcessedItems WHERE item_hash = ?', (item_hash,))
            return cursor.fetchone() is not None

    def record_item(self, entry_id: str, subject: str, received_time: str, 
                    target_pst: str, target_folder: str, 
                    attachment_count: int, attachment_size_mb: float):
        item_hash = self._generate_hash(entry_id, subject, received_time)
        now = datetime.now().isoformat()
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute('''
                INSERT OR REPLACE INTO ProcessedItems 
                (item_hash, entry_id, subject, received_time, target_pst, target_folder, attachment_count, attachment_size_mb, processed_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (item_hash, entry_id, subject, received_time, target_pst, target_folder, attachment_count, attachment_size_mb, now))
            conn.commit()

    def start_session(self) -> int:
        now = datetime.now().isoformat()
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute('INSERT INTO SessionLogs (start_time, status) VALUES (?, ?)', (now, 'RUNNING'))
            conn.commit()
            return cursor.lastrowid

    def update_session(self, session_id: int, last_folder: str, status: str = 'RUNNING'):
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute('''
                UPDATE SessionLogs SET last_processed_folder = ?, status = ? WHERE session_id = ?
            ''', (last_folder, status, session_id))
            conn.commit()

    def get_summary_report(self) -> Dict[str, Any]:
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT target_pst, COUNT(*) as mail_count, 
                       SUM(attachment_count) as total_attachments,
                       SUM(attachment_size_mb) as total_attachment_size_mb
                FROM ProcessedItems
                GROUP BY target_pst
            ''')
            rows = cursor.fetchall()
            
            report = []
            for row in rows:
                report.append({
                    "target_pst": row[0],
                    "mail_count": row[1],
                    "total_attachments": row[2] or 0,
                    "total_attachment_size_mb": round(row[3] or 0.0, 2)
                })
            return {"pst_summary": report}
