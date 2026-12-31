import os
import secrets
import sqlite3
import tempfile
from pathlib import Path

from sqlalchemy import event
from werkzeug.security import generate_password_hash

from models import SystemConfig, User, db


def secret_key(directory):
    if os.getenv("SECRET_KEY"):
        return os.environ["SECRET_KEY"]
    path = Path(directory) / ".secret_key"
    if not path.exists():
        with tempfile.NamedTemporaryFile(dir=directory, delete=False) as f:
            f.write(secrets.token_hex(32).encode())
        try:
            os.link(f.name, path)
        except FileExistsError:
            pass
        finally:
            os.unlink(f.name)
    key = path.read_text().strip()
    if not key:
        raise RuntimeError("Empty session key")
    return key


def configure_sqlite(connection, record):
    connection.execute("PRAGMA busy_timeout=15000")


def ensure_journal_mode(path):
    # WAL persists in the database header. Older deployments may need to switch
    # back once, before the pool opens any connections on network storage.
    mode = os.getenv("HOMEWORK_SQLITE_JOURNAL", "DELETE").strip().upper()
    if mode not in {"DELETE", "WAL"}:
        raise ValueError("HOMEWORK_SQLITE_JOURNAL must be DELETE or WAL")
    conn = sqlite3.connect(path, timeout=15)
    try:
        current = conn.execute("PRAGMA journal_mode").fetchone()[0].upper()
        if current != mode:
            actual = conn.execute("PRAGMA journal_mode=" + mode).fetchone()[0].upper()
            if actual != mode:
                raise RuntimeError(f"SQLite journal mode is {actual}, expected {mode}")
    finally:
        conn.close()


def initialize(DATA_DIR):
    db_path = os.path.join(DATA_DIR, "database.db")
    ensure_journal_mode(db_path)
    event.listen(db.engine, "connect", configure_sqlite)
    db.create_all()

    if os.path.exists(db_path):
        conn = sqlite3.connect(db_path, timeout=15)
        cursor = conn.cursor()
        cursor.execute("BEGIN IMMEDIATE")

        cursor.execute("PRAGMA table_info(user)")
        user_columns = [col[1] for col in cursor.fetchall()]
        if "class_name" not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN class_name VARCHAR(50) DEFAULT '默认班级'")
        if "major" not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN major VARCHAR(100)")
        if "email" not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN email VARCHAR(100)")
        if "known_fingerprints" not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN known_fingerprints VARCHAR(255)")

        cursor.execute("PRAGMA table_info(assignment)")
        assign_columns = [col[1] for col in cursor.fetchall()]
        if "class_name" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN class_name VARCHAR(50) DEFAULT '全部班级'")
        if "is_forced_closed" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN is_forced_closed BOOLEAN DEFAULT 0")
        if "is_archived" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN is_archived BOOLEAN DEFAULT 0")
        if "publish_time" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN publish_time DATETIME")
            cursor.execute(
                "UPDATE assignment SET publish_time = CURRENT_TIMESTAMP WHERE publish_time IS NULL"
            )
        if "upload_limit_mb" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN upload_limit_mb INTEGER NOT NULL DEFAULT 20")
        if "use_major_filename" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN use_major_filename BOOLEAN DEFAULT 0")
        if "check_keyword" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN check_keyword VARCHAR(50)")
        if "materials" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN materials TEXT")
        if "reminder_sent" not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN reminder_sent BOOLEAN DEFAULT 0")

        cursor.execute("PRAGMA table_info(submission)")
        sub_columns = [col[1] for col in cursor.fetchall()]
        if "is_cleared" not in sub_columns:
            cursor.execute("ALTER TABLE submission ADD COLUMN is_cleared BOOLEAN DEFAULT 0")

        cursor.execute("PRAGMA table_info(system_config)")
        sys_columns = [col[1] for col in cursor.fetchall()]
        if sys_columns:
            if "start_time" not in sys_columns:
                cursor.execute("ALTER TABLE system_config ADD COLUMN start_time DATETIME")
            if "end_time" not in sys_columns:
                cursor.execute("ALTER TABLE system_config ADD COLUMN end_time DATETIME")

        # Duplicate rows remain available for manual recovery. Never remove their files.
        if not cursor.execute(
            "SELECT 1 FROM sqlite_master WHERE type='index' AND name='uq_submission_student'"
        ).fetchone():
            statements = """
                CREATE TABLE IF NOT EXISTS submission_history AS SELECT * FROM submission WHERE 0;
                CREATE TEMP TABLE duplicates AS
                    SELECT id FROM (SELECT id, row_number() OVER (
                        PARTITION BY assignment_id, student_id ORDER BY submit_time DESC, id DESC
                    ) AS n FROM submission) WHERE n > 1;
                INSERT INTO submission_history SELECT * FROM submission WHERE id IN duplicates;
                DELETE FROM submission WHERE id IN duplicates;
                CREATE UNIQUE INDEX IF NOT EXISTS uq_submission_student ON submission(assignment_id,student_id);
            """
            for statement in statements.split(";"):
                if statement.strip():
                    cursor.execute(statement)
        conn.commit()
        conn.close()

    if not User.query.filter_by(username="admin").first():
        db.session.add(
            User(
                username="admin",
                password_hash=generate_password_hash("admin123"),
                role="admin",
                name="超级管理员",
                class_name="系统",
            )
        )
        db.session.commit()

    if not SystemConfig.query.first():
        db.session.add(SystemConfig())
        db.session.commit()
