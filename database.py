"""SQLite schema for each semester."""
import ink

SCHEMA = """
CREATE TABLE IF NOT EXISTS teachers (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL,
    email TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY,
    student_no TEXT NOT NULL UNIQUE,
    name TEXT NOT NULL,
    email TEXT NOT NULL,
    note TEXT DEFAULT '',
    class_name TEXT NOT NULL DEFAULT '',
    group_name TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS courses (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL,
    code TEXT NOT NULL UNIQUE
);
CREATE TABLE IF NOT EXISTS enrollments (
    id INTEGER PRIMARY KEY,
    course_id INTEGER NOT NULL REFERENCES courses(id),
    student_id INTEGER NOT NULL REFERENCES students(id),
    UNIQUE(course_id, student_id)
);
CREATE TABLE IF NOT EXISTS assignments (
    id INTEGER PRIMARY KEY,
    course_id INTEGER NOT NULL REFERENCES courses(id),
    seq_no INTEGER NOT NULL,
    title TEXT NOT NULL,
    due_at TEXT NOT NULL,
    group_name TEXT NOT NULL DEFAULT '',
    UNIQUE(course_id, seq_no)
);
CREATE TABLE IF NOT EXISTS submissions (
    id INTEGER PRIMARY KEY,
    assignment_id INTEGER NOT NULL REFERENCES assignments(id),
    student_id INTEGER NOT NULL REFERENCES students(id),
    original_filename TEXT NOT NULL,
    stored_path TEXT NOT NULL,
    submitted_at TEXT NOT NULL,
    size INTEGER NOT NULL,
    status TEXT NOT NULL DEFAULT 'submitted',
    source TEXT NOT NULL DEFAULT 'local',
    UNIQUE(assignment_id, student_id)
);
CREATE TABLE IF NOT EXISTS grades (
    id INTEGER PRIMARY KEY,
    assignment_id INTEGER NOT NULL REFERENCES assignments(id),
    student_id INTEGER NOT NULL REFERENCES students(id),
    grade TEXT NOT NULL,
    comment TEXT NOT NULL DEFAULT '',
    graded_at TEXT NOT NULL,
    UNIQUE(assignment_id, student_id)
);
CREATE TABLE IF NOT EXISTS email_jobs (
    id INTEGER PRIMARY KEY,
    assignment_id INTEGER NOT NULL,
    kind TEXT NOT NULL DEFAULT 'feedback',
    status TEXT NOT NULL DEFAULT 'queued',
    total INTEGER NOT NULL DEFAULT 0,
    sent INTEGER NOT NULL DEFAULT 0,
    failed INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL,
    started_at TEXT,
    finished_at TEXT,
    error TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS email_job_items (
    id INTEGER PRIMARY KEY,
    job_id INTEGER NOT NULL REFERENCES email_jobs(id),
    student_id INTEGER NOT NULL,
    student_no TEXT NOT NULL,
    name TEXT NOT NULL,
    email TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'pending',
    attempts INTEGER NOT NULL DEFAULT 0,
    last_error TEXT DEFAULT '',
    message_id TEXT DEFAULT '',
    updated_at TEXT,
    UNIQUE(job_id, student_id)
);
CREATE TABLE IF NOT EXISTS email_log (
    id INTEGER PRIMARY KEY,
    job_id INTEGER,
    assignment_id INTEGER NOT NULL,
    student_id INTEGER NOT NULL,
    kind TEXT NOT NULL,
    to_email TEXT NOT NULL,
    subject TEXT NOT NULL,
    message_id TEXT DEFAULT '',
    status TEXT NOT NULL,
    error TEXT DEFAULT '',
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS app_settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS grade_history (
    id INTEGER PRIMARY KEY,
    assignment_id INTEGER NOT NULL,
    student_id INTEGER NOT NULL,
    grade TEXT NOT NULL,
    comment TEXT NOT NULL DEFAULT '',
    graded_at TEXT NOT NULL,
    archived_at TEXT NOT NULL,
    reason TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS email_scan_cache (
    assignment_id INTEGER NOT NULL,
    uid TEXT NOT NULL,
    message_id TEXT DEFAULT '',
    status TEXT NOT NULL,
    scanned_at TEXT NOT NULL,
    PRIMARY KEY (assignment_id, uid)
);
CREATE TABLE IF NOT EXISTS pending_emails (
    id INTEGER PRIMARY KEY,
    uid TEXT NOT NULL UNIQUE,
    sender TEXT DEFAULT '',
    subject TEXT DEFAULT '',
    email_date TEXT DEFAULT '',
    reason TEXT DEFAULT '',
    attachment TEXT DEFAULT '',
    student_id INTEGER,
    status TEXT NOT NULL DEFAULT 'pending',
    created_at TEXT NOT NULL,
    resolved_at TEXT
);
CREATE TABLE IF NOT EXISTS pending_replies (
    id INTEGER PRIMARY KEY,
    pending_id INTEGER NOT NULL REFERENCES pending_emails(id),
    to_email TEXT NOT NULL,
    template_key TEXT NOT NULL,
    subject TEXT NOT NULL,
    message_id TEXT DEFAULT '',
    status TEXT NOT NULL,
    error TEXT DEFAULT '',
    created_at TEXT NOT NULL
);
"""


def create_tables(con):
    con.executescript(SCHEMA + ink.SCHEMA)


def enroll_all(con):
    con.execute("""
        INSERT OR IGNORE INTO enrollments(course_id,student_id)
        SELECT c.id,s.id FROM courses c CROSS JOIN students s WHERE c.code='gaoshu'
    """)
