import sqlite3
import os
import re
from contextlib import contextmanager

DB_PATH = os.path.join(os.path.dirname(__file__), "alamati.db")
UPLOAD_DIR = os.path.join(os.path.dirname(__file__), "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
IS_POSTGRES = DATABASE_URL.startswith("postgres://") or DATABASE_URL.startswith("postgresql://")
DB_BACKEND = "postgresql" if IS_POSTGRES else "sqlite"


def _translate_sql_for_pg(sql: str) -> str:
    """Translates SQLite-flavored SQL statements cleanly to PostgreSQL."""
    s = sql
    s = re.sub(r"INTEGER\s+PRIMARY\s+KEY\s+AUTOINCREMENT", "SERIAL PRIMARY KEY", s, flags=re.IGNORECASE)
    s = re.sub(r"\bBLOB\b", "BYTEA", s)
    s = re.sub(r"\bREAL\b", "DOUBLE PRECISION", s)
    # Handle INSERT OR IGNORE -> INSERT ... ON CONFLICT DO NOTHING
    is_insert_ignore = bool(re.search(r"INSERT\s+OR\s+IGNORE\s+INTO", s, flags=re.IGNORECASE))
    if is_insert_ignore:
        s = re.sub(r"INSERT\s+OR\s+IGNORE\s+INTO", "INSERT INTO", s, flags=re.IGNORECASE)
        s = s.rstrip().rstrip(";") + " ON CONFLICT DO NOTHING"
    # Replace SQLite ? placeholders with PostgreSQL %s
    s = s.replace("?", "%s")
    return s


class _PgCursorWrapper:
    def __init__(self, cur, lastrowid=None):
        self._cur = cur
        self.lastrowid = lastrowid

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()


class _PgConnectionWrapper:
    """Drop-in sqlite3-compatible wrapper around psycopg3 PostgreSQL connection."""

    def __init__(self, conn):
        self._conn = conn

    def execute(self, sql: str, params=()):
        stripped = sql.strip()
        # Handle PRAGMA table_info(tbl) -> PostgreSQL information_schema
        m_pragma = re.match(r"PRAGMA\s+table_info\((\w+)\)", stripped, flags=re.IGNORECASE)
        if m_pragma:
            tbl = m_pragma.group(1).lower()
            cur = self._conn.cursor()
            cur.execute(
                "SELECT column_name AS name FROM information_schema.columns WHERE table_name = %s",
                (tbl,),
            )
            return _PgCursorWrapper(cur)
        if re.search(r"FROM\s+sqlite_master", stripped, flags=re.IGNORECASE):
            cur = self._conn.cursor()
            cur.execute(
                "SELECT table_name AS name FROM information_schema.tables WHERE table_schema = 'public'"
            )
            return _PgCursorWrapper(cur)
        if re.match(r"PRAGMA\s+foreign_keys", stripped, flags=re.IGNORECASE):
            cur = self._conn.cursor()
            cur.execute("SELECT 1")
            return _PgCursorWrapper(cur)

        pg_sql = _translate_sql_for_pg(stripped)
        cur = self._conn.cursor()
        # Automatically append RETURNING id on INSERT INTO tables that have serial id
        wants_id = (
            pg_sql.upper().startswith("INSERT INTO")
            and "ON CONFLICT" not in pg_sql.upper()
            and "RETURNING" not in pg_sql.upper()
            and "platform_settings" not in pg_sql.lower()
        )
        if wants_id:
            try:
                cur.execute(pg_sql.rstrip(";") + " RETURNING id", params or ())
                row = cur.fetchone()
                last_id = row["id"] if row and "id" in row else None
                return _PgCursorWrapper(cur, lastrowid=last_id)
            except Exception:
                self._conn.rollback()
                cur = self._conn.cursor()
                cur.execute(pg_sql, params or ())
                return _PgCursorWrapper(cur)
        cur.execute(pg_sql, params or ())
        return _PgCursorWrapper(cur)

    def executescript(self, script: str):
        for stmt in script.split(";"):
            st = stmt.strip()
            if st:
                self.execute(st)

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        self._conn.close()


@contextmanager
def get_db():
    if IS_POSTGRES:
        import psycopg
        from psycopg.rows import dict_row

        pg_url = DATABASE_URL
        if pg_url.startswith("postgres://"):
            pg_url = "postgresql://" + pg_url[len("postgres://") :]
        raw_conn = psycopg.connect(pg_url, row_factory=dict_row)
        conn = _PgConnectionWrapper(raw_conn)
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
    else:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def init_db():
    with get_db() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                phone TEXT DEFAULT '',
                school_name TEXT DEFAULT '',
                wilaya TEXT DEFAULT 'الجزائر',
                level TEXT DEFAULT 'middle',
                subject TEXT DEFAULT '',
                role TEXT NOT NULL DEFAULT 'teacher',
                is_active INTEGER NOT NULL DEFAULT 1,
                plan TEXT NOT NULL DEFAULT 'free',
                scan_quota INTEGER NOT NULL DEFAULT 20,
                scans_used INTEGER NOT NULL DEFAULT 0,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS announcements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                message TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS classes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                subject TEXT DEFAULT '',
                level TEXT NOT NULL DEFAULT 'middle',
                max_grade REAL NOT NULL DEFAULT 20.0,
                has_test2 INTEGER NOT NULL DEFAULT 1,
                term TEXT DEFAULT 'الفصل الأول',
                academic_year TEXT DEFAULT '2026/2027',
                original_filename TEXT DEFAULT '',
                stored_excel_path TEXT DEFAULT '',
                workbook_id TEXT DEFAULT '',
                sheet_name TEXT DEFAULT '',
                excel_mapping_json TEXT DEFAULT '{}',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS students (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                class_id INTEGER NOT NULL,
                row_index INTEGER NOT NULL,
                student_code TEXT DEFAULT '',
                last_name TEXT NOT NULL,
                first_name TEXT NOT NULL,
                birth_date TEXT DEFAULT '',
                eval_grade TEXT DEFAULT '',
                test1_grade TEXT DEFAULT '',
                test2_grade TEXT DEFAULT '',
                exam_grade TEXT DEFAULT '',
                average REAL,
                remark TEXT DEFAULT '',
                FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS scan_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                class_id INTEGER NOT NULL,
                target_column TEXT NOT NULL,
                mode TEXT NOT NULL,
                matched_count INTEGER DEFAULT 0,
                flagged_count INTEGER DEFAULT 0,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS continuous_assessments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                class_id INTEGER NOT NULL,
                student_id INTEGER UNIQUE NOT NULL,
                behavior REAL DEFAULT 0,
                attendance_score REAL DEFAULT 0,
                tools REAL DEFAULT 0,
                notebook REAL DEFAULT 0,
                participation REAL DEFAULT 0,
                effectiveness REAL DEFAULT 0,
                written_work REAL DEFAULT 0,
                homework REAL DEFAULT 0,
                teamwork REAL DEFAULT 0,
                initiative REAL DEFAULT 0,
                total_score REAL DEFAULT 0,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE,
                FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS attendance_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                class_id INTEGER NOT NULL,
                student_id INTEGER NOT NULL,
                record_date TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'present',
                note TEXT DEFAULT '',
                UNIQUE(class_id, student_id, record_date),
                FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE,
                FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS graded_papers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                class_id INTEGER,
                student_id INTEGER,
                student_name TEXT DEFAULT '',
                class_name TEXT DEFAULT '',
                subject_name TEXT DEFAULT '',
                grade_year TEXT DEFAULT '',
                total_score REAL DEFAULT 0,
                max_score REAL DEFAULT 20,
                handwriting_quality TEXT DEFAULT '',
                pedagogical_remark TEXT DEFAULT '',
                result_json TEXT DEFAULT '{}',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS lesson_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                class_id INTEGER NOT NULL,
                log_date TEXT NOT NULL,
                unit_name TEXT DEFAULT '',
                lesson_title TEXT NOT NULL,
                progress_note TEXT DEFAULT '',
                homework TEXT DEFAULT '',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS student_term_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                class_id INTEGER NOT NULL,
                student_id INTEGER UNIQUE NOT NULL,
                term1_avg REAL,
                term2_avg REAL,
                term3_avg REAL,
                annual_avg REAL,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE,
                FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS generated_exams (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                title TEXT NOT NULL,
                subject TEXT DEFAULT '',
                grade_year TEXT DEFAULT '',
                exam_type TEXT DEFAULT 'اختبار',
                exam_json TEXT DEFAULT '{}',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS payment_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                plan_key TEXT NOT NULL,
                amount_dzd INTEGER NOT NULL,
                sender_rip TEXT DEFAULT '',
                reference_note TEXT DEFAULT '',
                receipt_path TEXT DEFAULT '',
                receipt_filename TEXT DEFAULT '',
                receipt_b64 TEXT DEFAULT '',
                status TEXT NOT NULL DEFAULT 'pending',
                admin_note TEXT DEFAULT '',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                reviewed_at TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS platform_settings (
                key TEXT PRIMARY KEY,
                value TEXT DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS activation_codes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                code TEXT UNIQUE NOT NULL,
                plan_key TEXT NOT NULL DEFAULT 'term',
                scan_quota INTEGER NOT NULL DEFAULT 500,
                note TEXT DEFAULT '',
                is_used INTEGER NOT NULL DEFAULT 0,
                used_by_user_id INTEGER,
                used_by_email TEXT DEFAULT '',
                used_at TIMESTAMP,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS teacher_feedback (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                category TEXT NOT NULL DEFAULT 'feature',
                message TEXT NOT NULL,
                page_context TEXT DEFAULT '/',
                status TEXT NOT NULL DEFAULT 'new',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
            );
        """)
        # Safe migration for existing databases
        cols = [r["name"] for r in conn.execute("PRAGMA table_info(classes)").fetchall()]
        if "has_test2" not in cols:
            conn.execute("ALTER TABLE classes ADD COLUMN has_test2 INTEGER NOT NULL DEFAULT 1")
        if "workbook_id" not in cols:
            conn.execute("ALTER TABLE classes ADD COLUMN workbook_id TEXT DEFAULT ''")
        if "sheet_name" not in cols:
            conn.execute("ALTER TABLE classes ADD COLUMN sheet_name TEXT DEFAULT ''")
        if "original_excel_blob" not in cols:
            conn.execute("ALTER TABLE classes ADD COLUMN original_excel_blob BLOB")

        ucols = [r["name"] for r in conn.execute("PRAGMA table_info(users)").fetchall()]
        user_migrations = [
            ("phone", "TEXT DEFAULT ''"),
            ("subject", "TEXT DEFAULT ''"),
            ("role", "TEXT NOT NULL DEFAULT 'teacher'"),
            ("is_active", "INTEGER NOT NULL DEFAULT 1"),
            ("plan", "TEXT NOT NULL DEFAULT 'free'"),
            ("scan_quota", "INTEGER NOT NULL DEFAULT 20"),
            ("scans_used", "INTEGER NOT NULL DEFAULT 0"),
            ("plan_expires_at", "TEXT DEFAULT ''"),
            ("referral_code", "TEXT DEFAULT ''"),
            ("referred_by", "INTEGER"),
            ("referral_count", "INTEGER NOT NULL DEFAULT 0"),
        ]
        for col_name, col_def in user_migrations:
            if col_name not in ucols:
                conn.execute(f"ALTER TABLE users ADD COLUMN {col_name} {col_def}")

        pcols = [r["name"] for r in conn.execute("PRAGMA table_info(payment_requests)").fetchall()]
        if "receipt_b64" not in pcols:
            conn.execute("ALTER TABLE payment_requests ADD COLUMN receipt_b64 TEXT DEFAULT ''")

        # Seed default BaridiMob settings if not present
        default_settings = {
            "baridimob_rip": "00799999000000000000",
            "baridimob_ccp": "00000000 / 00",
            "baridimob_holder": "الدكتور محمد فتحة — منصة الفاتح",
            "baridimob_phone": "0550 00 00 00",
            "baridimob_note": "أرسل مبلغ الباقة المختارة عبر مركز البريد أو عبر تطبيق بريدي موب (BaridiMob)، ثم قم برفع صورة وصل التحويل فقط دون إضافة أي بيانات شخصية. ملاحظة هامة للحماية من الاحتيال: لا تكتب أبداً بيانات بطاقتك الذهبية أو رقم حسابك البريدي مهما كان الأمر، فالتطبيق لا يطلب منكم هذه الأمور أبداً، يكفي فقط تصوير ورفع صورة الوصل الذي قمت بالتحويل به.",
        }
        for k, v in default_settings.items():
            conn.execute(
                "INSERT OR IGNORE INTO platform_settings (key, value) VALUES (?, ?)", (k, v)
            )

        # Performance indexes for instant queries even with thousands of students
        conn.executescript("""
            CREATE INDEX IF NOT EXISTS idx_classes_user_id ON classes(user_id);
            CREATE INDEX IF NOT EXISTS idx_classes_workbook_id ON classes(workbook_id);
            CREATE INDEX IF NOT EXISTS idx_students_class_id ON students(class_id);
            CREATE INDEX IF NOT EXISTS idx_scan_logs_class_id ON scan_logs(class_id);
            CREATE INDEX IF NOT EXISTS idx_ca_class_id ON continuous_assessments(class_id);
            CREATE INDEX IF NOT EXISTS idx_att_class_date ON attendance_records(class_id, record_date);
            CREATE INDEX IF NOT EXISTS idx_graded_papers_user_id ON graded_papers(user_id);
            CREATE INDEX IF NOT EXISTS idx_lesson_logs_class_id ON lesson_logs(class_id);
            CREATE INDEX IF NOT EXISTS idx_term_records_class_id ON student_term_records(class_id);
            CREATE INDEX IF NOT EXISTS idx_generated_exams_user_id ON generated_exams(user_id);
            CREATE INDEX IF NOT EXISTS idx_payment_requests_status ON payment_requests(status, created_at);
        """)
