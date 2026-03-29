"""
SQLite 데이터베이스 — 업로드 이력 / 이벤트 / 검토 대기 관리
"""

import sqlite3
import os
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Railway Volume 마운트 경로 지원 (DATA_DIR 환경변수로 지정)
_DATA_DIR = os.environ.get("DATA_DIR", BASE_DIR)
os.makedirs(_DATA_DIR, exist_ok=True)
DB_PATH  = os.path.join(_DATA_DIR, "app.db")


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """테이블 초기화 (앱 시작 시 1회 실행)"""
    conn = get_conn()
    cur  = conn.cursor()

    cur.executescript("""
    CREATE TABLE IF NOT EXISTS uploaded_files (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        md5_hash        TEXT NOT NULL,
        filename        TEXT NOT NULL,
        taken_at        TEXT,
        file_size       INTEGER,
        media_type      TEXT,
        event_name      TEXT,
        google_media_id TEXT,
        uploaded_by     TEXT,
        uploaded_at     TEXT NOT NULL,
        status          TEXT NOT NULL DEFAULT 'uploaded'
    );

    CREATE INDEX IF NOT EXISTS idx_md5 ON uploaded_files(md5_hash);
    CREATE INDEX IF NOT EXISTS idx_filename_taken ON uploaded_files(filename, taken_at);

    CREATE TABLE IF NOT EXISTS events (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        name            TEXT NOT NULL UNIQUE,
        google_album_id TEXT,
        created_at      TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS pending_reviews (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        filename        TEXT NOT NULL,
        temp_path       TEXT NOT NULL,
        detect_reason   TEXT,
        created_at      TEXT NOT NULL,
        resolved        INTEGER NOT NULL DEFAULT 0,
        action          TEXT
    );
    """)

    conn.commit()
    conn.close()


# ── 업로드 이력 ──────────────────────────────────────────

def is_duplicate(md5_hash: str, filename: str, taken_at: str) -> bool:
    """MD5 해시 또는 (파일명 + 촬영시간) 기준 중복 여부 확인"""
    conn = get_conn()
    cur  = conn.cursor()

    cur.execute("SELECT id FROM uploaded_files WHERE md5_hash = ?", (md5_hash,))
    if cur.fetchone():
        conn.close()
        return True

    if filename and taken_at:
        cur.execute(
            "SELECT id FROM uploaded_files WHERE filename = ? AND taken_at = ?",
            (filename, taken_at),
        )
        if cur.fetchone():
            conn.close()
            return True

    conn.close()
    return False


def save_uploaded(
    md5_hash, filename, taken_at, file_size, media_type,
    event_name, google_media_id, uploaded_by, status="uploaded"
):
    conn = get_conn()
    conn.execute(
        """INSERT INTO uploaded_files
           (md5_hash, filename, taken_at, file_size, media_type,
            event_name, google_media_id, uploaded_by, uploaded_at, status)
           VALUES (?,?,?,?,?,?,?,?,?,?)""",
        (md5_hash, filename, taken_at, file_size, media_type,
         event_name, google_media_id, uploaded_by,
         datetime.now().isoformat(), status),
    )
    conn.commit()
    conn.close()


def get_history(limit=100):
    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM uploaded_files ORDER BY uploaded_at DESC LIMIT ?", (limit,)
    ).fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_stats():
    conn = get_conn()
    cur  = conn.cursor()
    total    = cur.execute("SELECT COUNT(*) FROM uploaded_files WHERE status='uploaded'").fetchone()[0]
    skipped  = cur.execute("SELECT COUNT(*) FROM uploaded_files WHERE status='skipped'").fetchone()[0]
    pending  = cur.execute("SELECT COUNT(*) FROM pending_reviews WHERE resolved=0").fetchone()[0]
    conn.close()
    return {"uploaded": total, "skipped": skipped, "pending_review": pending}


# ── 이벤트 ──────────────────────────────────────────────

def get_events():
    conn = get_conn()
    rows = conn.execute("SELECT * FROM events ORDER BY created_at DESC").fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_or_create_event(name: str, google_album_id: str = None) -> dict:
    conn = get_conn()
    row = conn.execute("SELECT * FROM events WHERE name = ?", (name,)).fetchone()
    if row:
        conn.close()
        return dict(row)
    conn.execute(
        "INSERT INTO events (name, google_album_id, created_at) VALUES (?,?,?)",
        (name, google_album_id, datetime.now().isoformat()),
    )
    conn.commit()
    row = conn.execute("SELECT * FROM events WHERE name = ?", (name,)).fetchone()
    conn.close()
    return dict(row)


def update_event_album_id(name: str, album_id: str):
    conn = get_conn()
    conn.execute("UPDATE events SET google_album_id=? WHERE name=?", (album_id, name))
    conn.commit()
    conn.close()


# ── 검토 대기 ────────────────────────────────────────────

def add_pending(filename: str, temp_path: str, detect_reason: str):
    conn = get_conn()
    conn.execute(
        "INSERT INTO pending_reviews (filename, temp_path, detect_reason, created_at) VALUES (?,?,?,?)",
        (filename, temp_path, detect_reason, datetime.now().isoformat()),
    )
    conn.commit()
    conn.close()


def get_pending():
    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM pending_reviews WHERE resolved=0 ORDER BY created_at DESC"
    ).fetchall()
    conn.close()
    return [dict(r) for r in rows]


def resolve_pending(pending_id: int, action: str):
    conn = get_conn()
    conn.execute(
        "UPDATE pending_reviews SET resolved=1, action=? WHERE id=?",
        (action, pending_id),
    )
    conn.commit()
    conn.close()
