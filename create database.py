import sqlite3

DB_NAME = "database.db"

conn = sqlite3.connect(DB_NAME)
c = conn.cursor()

c.execute("""
CREATE TABLE IF NOT EXISTS requests (
    id INTEGER PRIMARY KEY AUTOINCREMENT,

    request_type TEXT NOT NULL,

    title TEXT,
    fullname TEXT,
    student_id TEXT,
    phone TEXT,

    generation TEXT,
    group_name TEXT,
    major TEXT,
    faculty TEXT,

    subject_name TEXT,
    subject_code TEXT,
    section TEXT,
    teacher TEXT,

    term TEXT,
    academic_year TEXT,

    day TEXT,
    month TEXT,
    year TEXT,

    reason TEXT,
    status TEXT DEFAULT 'รอตรวจ',
    created_at TEXT
)
""")

conn.commit()
conn.close()

print("✅ สร้าง database.db และตาราง requests (มี phone) เรียบร้อยแล้ว")
