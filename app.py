from flask import Flask, render_template, request, redirect, send_file, session
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import sqlite3, os
from datetime import datetime

# ================= APP =================
app = Flask(__name__)
app.secret_key = "secret123"

DB_NAME = "database.db"
OUTPUT_DIR = "output"
TEMPLATE_DIR = "word_templates"

os.makedirs(OUTPUT_DIR, exist_ok=True)

# ================= UTILS =================
def safe(v):
    return v if v else ""

def safe_filename(name: str):
    return (
        name.replace("/", "_")
            .replace("\\", "_")
            .replace(":", "")
            .replace("*", "")
            .replace("?", "")
            .replace('"', "")
            .replace("<", "")
            .replace(">", "")
            .replace("|", "")
    )

def set_th_sarabun(paragraph, size=16, bold=False):
    for run in paragraph.runs:
        run.font.name = 'TH SarabunPSK'
        run.font.size = Pt(size)
        run.font.bold = bold
        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'TH SarabunPSK')

# ================= CONFIG =================
REQUEST_TYPES = {
    "edit_subject": {
        "name": "คำร้องขอแก้ไขรายวิชา",
        "template": "edit_subject.docx"
    },
    "open_special": {
        "name": "คำร้องขอเปิดรายวิชาพิเศษ",
        "template": "open_special.docx"
    },
    "leave_restore": {
        "name": "คำร้องขอพักการเรียน/คืนสภาพการเป็นนักศึกษา",
        "template": "leave_restore.docx"
    }
}

# ================= DATABASE =================
def db():
    return sqlite3.connect(DB_NAME)

def init_db():
    conn = db()
    c = conn.cursor()
    c.execute("""
    CREATE TABLE IF NOT EXISTS requests (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        request_type TEXT,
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

init_db()

# ================= HOME =================
@app.route("/")
def home():
    return render_template("home.html")

# ================= STUDENT FORM =================
@app.route("/form", methods=["GET", "POST"])
def student_form():
    if request.method == "POST":
        conn = db()
        c = conn.cursor()
        c.execute("""
        INSERT INTO requests (
            request_type, title, fullname, student_id, phone,
            generation, group_name, major, faculty,
            subject_name, subject_code, section, teacher,
            term, academic_year, day, month, year, reason, created_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, (
            request.form["request_type"],
            request.form["title"],
            request.form["fullname"],
            request.form["student_id"],
            request.form["phone"],
            request.form["generation"],
            request.form["group_name"],
            request.form["major"],
            request.form["faculty"],
            request.form.get("subject_name"),
            request.form.get("subject_code"),
            request.form.get("section"),
            request.form.get("teacher"),
            request.form["term"],
            request.form["academic_year"],
            request.form["day"],
            request.form["month"],
            request.form["year"],
            request.form["reason"],
            datetime.now().strftime("%d/%m/%Y")
        ))
        conn.commit()
        conn.close()
        return "✅ บันทึกข้อมูลเรียบร้อยแล้ว"

    return render_template("student_form.html", types=REQUEST_TYPES)

# ================= TEACHER LOGIN =================
@app.route("/teacher/login", methods=["GET", "POST"])
def teacher_login():
    if request.method == "POST":
        if request.form["username"] == "admin" and request.form["password"] == "1234":
            session["teacher"] = True
            return redirect("/teacher")
    return render_template("teacher_login.html")

# ================= DASHBOARD =================
@app.route("/teacher")
def teacher_dashboard():
    if not session.get("teacher"):
        return redirect("/teacher/login")

    conn = db()
    c = conn.cursor()
    c.execute("SELECT * FROM requests ORDER BY id DESC")
    rows = c.fetchall()
    conn.close()

    return render_template("teacher_dashboard.html", rows=rows, types=REQUEST_TYPES)

# ================= APPROVE =================
@app.route("/teacher/approve/<int:id>")
def approve(id):
    if not session.get("teacher"):
        return redirect("/teacher/login")

    conn = db()
    c = conn.cursor()
    c.execute("UPDATE requests SET status='อนุมัติ' WHERE id=?", (id,))
    conn.commit()
    conn.close()
    return redirect("/teacher")

# ================= EXPORT WORD =================
@app.route("/export/word/<int:id>")
def export_word(id):
    if not session.get("teacher"):
        return redirect("/teacher/login")

    conn = db()
    c = conn.cursor()
    c.execute("SELECT * FROM requests WHERE id=?", (id,))
    r = c.fetchone()
    conn.close()

    request_type = r[1]
    template_file = REQUEST_TYPES[request_type]["template"]
    doc = Document(os.path.join(TEMPLATE_DIR, template_file))

    replace = {
        "{{title}}": safe(r[2]),
        "{{fullname}}": safe(r[3]),
        "{{student_id}}": safe(r[4]),
        "{{phone}}": safe(r[5]),
        "{{generation}}": safe(r[6]),
        "{{group_name}}": safe(r[7]),
        "{{major}}": safe(r[8]),
        "{{faculty}}": safe(r[9]),
        "{{subject_name}}": safe(r[10]),
        "{{subject_code}}": safe(r[11]),
        "{{section}}": safe(r[12]),
        "{{teacher}}": safe(r[13]),
        "{{term}}": safe(r[14]),
        "{{academic_year}}": safe(r[15]),
        "{{day}}": safe(r[16]),
        "{{month}}": safe(r[17]),
        "{{year}}": safe(r[18]),
        "{{reason}}": safe(r[19]),
    }

    for p in doc.paragraphs:
        for k, v in replace.items():
            if k in p.text:
                p.text = p.text.replace(k, v)
                set_th_sarabun(p, size=12)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for k, v in replace.items():
                        if k in p.text:
                            p.text = p.text.replace(k, v)
                    set_th_sarabun(p, size=12)

    raw_name = REQUEST_TYPES[request_type]["name"]
    safe_name = safe_filename(raw_name)
    filename = os.path.join(OUTPUT_DIR, f"{safe_name}_{r[4]}.docx")

    doc.save(filename)
    return send_file(filename, as_attachment=True)

# ================= RUN =================
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
