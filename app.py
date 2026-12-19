"""EduSync AI - a simple school portal for teachers and students.

Run locally:   streamlit run app.py
Features: Online Quiz, Attendance Report, Result, Course Material, Weekly Plan, Books.
Only PDF and Word (.docx) files can be uploaded, and reports download as PDF or Word.
"""
import io
import json
import re
import sqlite3
import uuid
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from fpdf import FPDF

st.set_page_config(page_title="EduSync AI", page_icon="🎓", layout="wide")

# ----------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------
DATA_DIR = Path("data")
UPLOAD_DIR = DATA_DIR / "uploads"
DB_PATH = DATA_DIR / "edusync.db"
ALLOWED_TYPES = ["pdf", "docx"]
MIME = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
}
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]

TEACHER_MENU = ["🏠 Dashboard", "📝 Online Quiz", "🗓️ Attendance Report", "📊 Result",
                "📚 Course Material", "🗒️ Weekly Plan", "📖 Books"]
STUDENT_MENU = TEACHER_MENU  # same sections, different content per role

UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

SCHEMA = """
CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE COLLATE NOCASE
);
CREATE TABLE IF NOT EXISTS quizzes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    title TEXT NOT NULL,
    course TEXT,
    created_at TEXT
);
CREATE TABLE IF NOT EXISTS questions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    quiz_id INTEGER NOT NULL,
    text TEXT NOT NULL,
    options TEXT NOT NULL,
    answer INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS results (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL,
    quiz_id INTEGER NOT NULL,
    score INTEGER NOT NULL,
    total INTEGER NOT NULL,
    taken_at TEXT,
    UNIQUE(student_id, quiz_id)
);
CREATE TABLE IF NOT EXISTS attendance (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL,
    day TEXT NOT NULL,
    present INTEGER NOT NULL,
    UNIQUE(student_id, day)
);
CREATE TABLE IF NOT EXISTS files (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    kind TEXT NOT NULL,
    title TEXT NOT NULL,
    course TEXT,
    stored_name TEXT NOT NULL,
    original_name TEXT NOT NULL,
    uploaded_at TEXT
);
CREATE TABLE IF NOT EXISTS plan (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    day TEXT NOT NULL,
    time TEXT,
    subject TEXT NOT NULL,
    topic TEXT
);
"""


# ----------------------------------------------------------------------------
# Database helpers
# ----------------------------------------------------------------------------
def _connect():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def run(sql, params=()):
    """Run an INSERT / UPDATE / DELETE and return the last row id."""
    conn = _connect()
    try:
        with conn:
            return conn.execute(sql, params).lastrowid
    finally:
        conn.close()


def query(sql, params=()):
    """Run a SELECT and return a pandas DataFrame."""
    conn = _connect()
    try:
        return pd.read_sql_query(sql, conn, params=params)
    finally:
        conn.close()


@st.cache_resource
def init_db():
    conn = _connect()
    try:
        with conn:
            conn.executescript(SCHEMA)
    finally:
        conn.close()
    return True


# ----------------------------------------------------------------------------
# Export helpers (PDF and Word)
# ----------------------------------------------------------------------------
def _latin(text):
    """The built-in PDF font only supports Latin-1 characters."""
    return str(text).encode("latin-1", "replace").decode("latin-1")


def make_pdf(title, df):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 10, _latin(title), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 7, f"Generated {datetime.now():%Y-%m-%d %H:%M} by EduSync AI",
             new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 10)
    if df.empty:
        pdf.cell(0, 8, "No data available.")
    else:
        with pdf.table() as table:
            header = table.row()
            for col in df.columns:
                header.cell(_latin(col))
            for _, rec in df.iterrows():
                row = table.row()
                for value in rec:
                    row.cell(_latin(value))
    return bytes(pdf.output())


def make_docx(title, df):
    doc = Document()
    doc.add_heading(title, level=1)
    doc.add_paragraph(f"Generated {datetime.now():%Y-%m-%d %H:%M} by EduSync AI")
    if df.empty:
        doc.add_paragraph("No data available.")
    else:
        table = doc.add_table(rows=1, cols=len(df.columns))
        table.style = "Table Grid"
        for i, col in enumerate(df.columns):
            table.rows[0].cells[i].text = str(col)
        for _, rec in df.iterrows():
            cells = table.add_row().cells
            for i, value in enumerate(rec):
                cells[i].text = str(value)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def show_table(title, df, key):
    """Show a table with PDF / Word download buttons under it."""
    if df.empty:
        st.info("Nothing to show yet.")
        return
    st.dataframe(df, width="stretch", hide_index=True)
    safe = re.sub(r"[^A-Za-z0-9]+", "_", title).strip("_").lower()
    c1, c2, _ = st.columns([1, 1, 3])
    c1.download_button("⬇️ Download PDF", make_pdf(title, df), f"{safe}.pdf",
                       MIME["pdf"], key=f"{key}_pdf", width="stretch")
    c2.download_button("⬇️ Download Word", make_docx(title, df), f"{safe}.docx",
                       MIME["docx"], key=f"{key}_docx", width="stretch")


# ----------------------------------------------------------------------------
# Look and feel
# ----------------------------------------------------------------------------
CSS = """
<style>
.block-container {padding-top: 1.5rem; max-width: 1150px;}
.hero {background: linear-gradient(120deg, #1e3a8a 0%, #3b82f6 100%);
       color: white; padding: 1.6rem 1.8rem; border-radius: 16px; margin-bottom: 1.2rem;}
.hero h1 {color: white; margin: 0; font-size: 2rem;}
.hero p {margin: .3rem 0 0; opacity: .9;}
.role-card {border: 1px solid rgba(128,128,128,.25); border-radius: 16px;
            padding: 1.4rem; text-align: center; height: 100%;}
.role-card h3 {margin: .2rem 0;}
.role-card .icon {font-size: 3rem;}
div[data-testid="stMetric"] {background: rgba(59,130,246,.08);
            border-radius: 12px; padding: .8rem 1rem;}
div.stButton > button {border-radius: 10px;}
@media (max-width: 640px) {.hero h1 {font-size: 1.5rem;}}
</style>
"""


def hero(subtitle):
    st.markdown(f'<div class="hero"><h1>🎓 EduSync AI</h1><p>{subtitle}</p></div>',
                unsafe_allow_html=True)


# ----------------------------------------------------------------------------
# File upload / download (PDF and Word only)
# ----------------------------------------------------------------------------
def save_upload(kind, title, course, uploaded):
    ext = Path(uploaded.name).suffix.lower().lstrip(".")
    if ext not in ALLOWED_TYPES:
        st.error("Only PDF and Word (.docx) files are allowed.")
        return False
    safe = re.sub(r"[^A-Za-z0-9._-]", "_", uploaded.name)
    stored = f"{uuid.uuid4().hex[:8]}_{safe}"
    (UPLOAD_DIR / stored).write_bytes(uploaded.getbuffer())
    run("INSERT INTO files (kind, title, course, stored_name, original_name, uploaded_at)"
        " VALUES (?,?,?,?,?,?)",
        (kind, title, course, stored, uploaded.name, f"{datetime.now():%Y-%m-%d %H:%M}"))
    return True


def files_page(kind, label, role):
    st.subheader(label)
    if role == "teacher":
        with st.expander(f"➕ Upload to {label}", expanded=False):
            with st.form(f"upload_{kind}", clear_on_submit=True):
                title = st.text_input("Title")
                course = st.text_input("Course / Subject")
                uploaded = st.file_uploader("PDF or Word file", type=ALLOWED_TYPES)
                if st.form_submit_button("Upload", type="primary"):
                    if not title.strip() or uploaded is None:
                        st.error("Please enter a title and choose a file.")
                    elif save_upload(kind, title.strip(), course.strip(), uploaded):
                        st.success("Uploaded.")
                        st.rerun()

    search = st.text_input("🔎 Search", key=f"search_{kind}", placeholder="Title or course")
    df = query("SELECT * FROM files WHERE kind = ? ORDER BY id DESC", (kind,))
    if search:
        mask = (df["title"].str.contains(search, case=False, na=False)
                | df["course"].str.contains(search, case=False, na=False))
        df = df[mask]
    if df.empty:
        st.info("No files yet.")
        return
    for _, f in df.iterrows():
        path = UPLOAD_DIR / f["stored_name"]
        ext = path.suffix.lower().lstrip(".")
        with st.container(border=True):
            c1, c2, c3 = st.columns([4, 1.4, 1])
            c1.markdown(f"**{f['title']}**  \n{f['course'] or '—'} · {f['original_name']}"
                        f" · {f['uploaded_at']}")
            if path.exists():
                c2.download_button("⬇️ Download", path.read_bytes(), f["original_name"],
                                   MIME.get(ext, "application/octet-stream"),
                                   key=f"dl_{kind}_{f['id']}", width="stretch")
            else:
                c2.caption("File missing")
            if role == "teacher" and c3.button("🗑️", key=f"del_{kind}_{f['id']}",
                                               help="Delete this file"):
                path.unlink(missing_ok=True)
                run("DELETE FROM files WHERE id = ?", (int(f["id"]),))
                st.rerun()


# ----------------------------------------------------------------------------
# Quiz
# ----------------------------------------------------------------------------
def quiz_teacher():
    st.subheader("Create a quiz")
    n = st.number_input("Number of questions", 1, 20, 3)
    with st.form("new_quiz"):
        title = st.text_input("Quiz title")
        course = st.text_input("Course / Subject")
        questions = []
        for i in range(int(n)):
            st.markdown(f"**Question {i + 1}**")
            text = st.text_input("Question", key=f"q{i}")
            cols = st.columns(2)
            opts = [cols[j % 2].text_input(f"Option {'ABCD'[j]}", key=f"q{i}o{j}")
                    for j in range(4)]
            ans = st.radio("Correct answer", list("ABCD"), horizontal=True, key=f"q{i}a")
            questions.append((text, opts, "ABCD".index(ans)))
        if st.form_submit_button("Save quiz", type="primary"):
            valid = title.strip() and all(q[0].strip() and all(o.strip() for o in q[1])
                                          for q in questions)
            if not valid:
                st.error("Please fill in the title, every question and all four options.")
            else:
                qid = run("INSERT INTO quizzes (title, course, created_at) VALUES (?,?,?)",
                          (title.strip(), course.strip(), f"{datetime.now():%Y-%m-%d %H:%M}"))
                for text, opts, ans in questions:
                    run("INSERT INTO questions (quiz_id, text, options, answer) VALUES (?,?,?,?)",
                        (qid, text.strip(), json.dumps([o.strip() for o in opts]), ans))
                st.success("Quiz saved.")

    st.subheader("Existing quizzes")
    quizzes = query("SELECT q.id, q.title, q.course, q.created_at,"
                    " (SELECT COUNT(*) FROM questions WHERE quiz_id = q.id) AS questions"
                    " FROM quizzes q ORDER BY q.id DESC")
    if quizzes.empty:
        st.info("No quizzes yet.")
        return
    st.dataframe(quizzes.drop(columns="id"), width="stretch", hide_index=True)
    choice = st.selectbox("Delete a quiz", quizzes["id"],
                          format_func=lambda i: quizzes.set_index("id").loc[i, "title"])
    if st.button("🗑️ Delete selected quiz"):
        run("DELETE FROM questions WHERE quiz_id = ?", (int(choice),))
        run("DELETE FROM results WHERE quiz_id = ?", (int(choice),))
        run("DELETE FROM quizzes WHERE id = ?", (int(choice),))
        st.rerun()


def quiz_student(student_id):
    quizzes = query("SELECT id, title, course FROM quizzes ORDER BY id DESC")
    if quizzes.empty:
        st.info("No quizzes available yet.")
        return
    qid = int(st.selectbox("Choose a quiz", quizzes["id"],
                           format_func=lambda i: quizzes.set_index("id").loc[i, "title"]))
    done = query("SELECT score, total FROM results WHERE student_id = ? AND quiz_id = ?",
                 (student_id, qid))
    if not done.empty:
        st.success(f"You already took this quiz: {done.iloc[0]['score']} / {done.iloc[0]['total']}")
        return
    qs = query("SELECT * FROM questions WHERE quiz_id = ? ORDER BY id", (qid,))
    with st.form(f"take_{qid}"):
        answers = []
        for i, q in qs.iterrows():
            options = json.loads(q["options"])
            answers.append(st.radio(f"{i + 1}. {q['text']}", options, index=None,
                                    key=f"take_{qid}_{q['id']}"))
        if st.form_submit_button("Submit answers", type="primary"):
            if any(a is None for a in answers):
                st.error("Please answer every question.")
            else:
                score = sum(json.loads(q["options"])[int(q["answer"])] == a
                            for (_, q), a in zip(qs.iterrows(), answers))
                run("INSERT INTO results (student_id, quiz_id, score, total, taken_at)"
                    " VALUES (?,?,?,?,?)",
                    (student_id, qid, int(score), len(qs), f"{datetime.now():%Y-%m-%d %H:%M}"))
                st.success(f"Done! Your score: {score} / {len(qs)}")
                st.balloons()


# ----------------------------------------------------------------------------
# Attendance
# ----------------------------------------------------------------------------
def attendance_teacher():
    st.subheader("Mark attendance")
    with st.expander("➕ Add a student"):
        with st.form("add_student", clear_on_submit=True):
            name = st.text_input("Student name")
            if st.form_submit_button("Add"):
                if name.strip():
                    run("INSERT OR IGNORE INTO students (name) VALUES (?)", (name.strip(),))
                    st.rerun()
    students = query("SELECT id, name FROM students ORDER BY name")
    if students.empty:
        st.info("Add students first (students are also added automatically when they sign in).")
        return
    day = st.date_input("Date", date.today())
    existing = query("SELECT student_id, present FROM attendance WHERE day = ?", (str(day),))
    status = dict(zip(existing["student_id"], existing["present"].astype(bool)))
    sheet = pd.DataFrame({"Student": students["name"],
                          "Present": [status.get(i, True) for i in students["id"]]})
    edited = st.data_editor(sheet, hide_index=True, width="stretch",
                            disabled=["Student"], key=f"att_{day}")
    if st.button("💾 Save attendance", type="primary"):
        for sid, present in zip(students["id"], edited["Present"]):
            run("INSERT INTO attendance (student_id, day, present) VALUES (?,?,?)"
                " ON CONFLICT(student_id, day) DO UPDATE SET present = excluded.present",
                (int(sid), str(day), int(bool(present))))
        st.success(f"Attendance saved for {day}.")

    st.subheader("Attendance summary")
    summary = query("SELECT s.name AS Student, COUNT(a.id) AS Days,"
                    " COALESCE(SUM(a.present), 0) AS Present"
                    " FROM students s LEFT JOIN attendance a ON a.student_id = s.id"
                    " GROUP BY s.id ORDER BY s.name")
    summary["Absent"] = summary["Days"] - summary["Present"]
    summary["Attendance %"] = (summary["Present"] / summary["Days"].replace(0, pd.NA) * 100
                               ).round(1).fillna(0)
    show_table("Attendance Summary", summary, "att_sum")


def attendance_student(student_id):
    df = query("SELECT day AS Date, CASE present WHEN 1 THEN 'Present' ELSE 'Absent' END"
               " AS Status FROM attendance WHERE student_id = ? ORDER BY day DESC",
               (student_id,))
    if not df.empty:
        pct = (df["Status"] == "Present").mean() * 100
        st.metric("Your attendance", f"{pct:.1f}%")
    show_table(f"Attendance Report - {st.session_state.name}", df, "att_me")


# ----------------------------------------------------------------------------
# Results
# ----------------------------------------------------------------------------
def results_page(role, student_id=None):
    sql = ("SELECT s.name AS Student, q.title AS Quiz, q.course AS Course,"
           " r.score AS Score, r.total AS Total,"
           " ROUND(100.0 * r.score / r.total, 1) AS 'Percent', r.taken_at AS Taken"
           " FROM results r JOIN students s ON s.id = r.student_id"
           " JOIN quizzes q ON q.id = r.quiz_id")
    if role == "student":
        df = query(sql + " WHERE r.student_id = ? ORDER BY r.id DESC", (student_id,))
        df = df.drop(columns="Student")
        title = f"Results - {st.session_state.name}"
    else:
        df = query(sql + " ORDER BY r.id DESC")
        title = "All Quiz Results"
    show_table(title, df, "results")


# ----------------------------------------------------------------------------
# Weekly plan
# ----------------------------------------------------------------------------
def plan_page(role):
    if role == "teacher":
        with st.expander("➕ Add to weekly plan"):
            with st.form("plan_form", clear_on_submit=True):
                c1, c2 = st.columns(2)
                day = c1.selectbox("Day", DAYS)
                time_ = c2.text_input("Time", placeholder="e.g. 09:00 - 10:00")
                subject = st.text_input("Subject")
                topic = st.text_input("Topic / Notes")
                if st.form_submit_button("Add", type="primary"):
                    if subject.strip():
                        run("INSERT INTO plan (day, time, subject, topic) VALUES (?,?,?,?)",
                            (day, time_.strip(), subject.strip(), topic.strip()))
                        st.rerun()
                    else:
                        st.error("Subject is required.")
    df = query("SELECT id, day, time, subject, topic FROM plan")
    if not df.empty:
        df["order"] = df["day"].map(DAYS.index)
        df = df.sort_values(["order", "time"]).drop(columns="order")
    view = df.drop(columns="id").rename(columns=str.title) if not df.empty else df
    show_table("Weekly Plan", view, "plan")
    if role == "teacher" and not df.empty:
        pick = st.selectbox("Remove an entry", df["id"],
                            format_func=lambda i: "{day} {time} - {subject}".format(
                                **df.set_index("id").loc[i]))
        if st.button("🗑️ Remove selected entry"):
            run("DELETE FROM plan WHERE id = ?", (int(pick),))
            st.rerun()


# ----------------------------------------------------------------------------
# Dashboard
# ----------------------------------------------------------------------------
def count(table, where="", params=()):
    return int(query(f"SELECT COUNT(*) AS n FROM {table} {where}", params).iloc[0]["n"])


def dashboard(role, student_id=None):
    if role == "teacher":
        a, b, c, d = st.columns(4)
        a.metric("Students", count("students"))
        b.metric("Quizzes", count("quizzes"))
        c.metric("Course materials", count("files", "WHERE kind='material'"))
        d.metric("Books", count("files", "WHERE kind='book'"))
    else:
        res = query("SELECT score, total FROM results WHERE student_id = ?", (student_id,))
        att = query("SELECT present FROM attendance WHERE student_id = ?", (student_id,))
        a, b, c, d = st.columns(4)
        a.metric("Quizzes available", count("quizzes"))
        b.metric("Quizzes taken", len(res))
        avg = f"{(res['score'].sum() / res['total'].sum() * 100):.0f}%" if len(res) else "—"
        c.metric("Average score", avg)
        d.metric("Attendance", f"{att['present'].mean() * 100:.0f}%" if len(att) else "—")
    st.write("Use the menu on the left to open a section.")


# ----------------------------------------------------------------------------
# Login screen and main router
# ----------------------------------------------------------------------------
def teacher_passcode():
    try:
        return str(st.secrets.get("TEACHER_PASSCODE", "teacher123"))
    except Exception:
        return "teacher123"


def landing():
    hero("Smart learning portal for teachers and students")
    st.markdown("### Choose your dashboard")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown('<div class="role-card"><div class="icon">👩‍🏫</div><h3>Teacher</h3>'
                    "<p>Create quizzes, take attendance, upload materials and plans.</p></div>",
                    unsafe_allow_html=True)
        if st.button("Open Teacher Dashboard", width="stretch", type="primary"):
            st.session_state.choice = "teacher"
    with c2:
        st.markdown('<div class="role-card"><div class="icon">🎒</div><h3>Student</h3>'
                    "<p>Take quizzes, check results and download your materials.</p></div>",
                    unsafe_allow_html=True)
        if st.button("Open Student Dashboard", width="stretch", type="primary"):
            st.session_state.choice = "student"

    choice = st.session_state.get("choice")
    if choice == "teacher":
        with st.form("teacher_login"):
            st.markdown("#### Teacher sign-in")
            code = st.text_input("Passcode", type="password")
            if st.form_submit_button("Sign in", type="primary"):
                if code == teacher_passcode():
                    st.session_state.update(role="teacher", name="Teacher")
                    st.rerun()
                else:
                    st.error("Wrong passcode.")
    elif choice == "student":
        with st.form("student_login"):
            st.markdown("#### Student sign-in")
            name = st.text_input("Your full name")
            if st.form_submit_button("Sign in", type="primary"):
                if name.strip():
                    run("INSERT OR IGNORE INTO students (name) VALUES (?)", (name.strip(),))
                    st.session_state.update(role="student", name=name.strip())
                    st.rerun()
                else:
                    st.error("Please enter your name.")


def main():
    init_db()
    st.markdown(CSS, unsafe_allow_html=True)
    role = st.session_state.get("role")
    if not role:
        landing()
        return

    student_id = None
    if role == "student":
        student_id = int(query("SELECT id FROM students WHERE name = ?",
                               (st.session_state.name,)).iloc[0]["id"])

    with st.sidebar:
        st.markdown("## 🎓 EduSync AI")
        st.caption(f"Signed in as **{st.session_state.name}** ({role})")
        page = st.radio("Menu", TEACHER_MENU if role == "teacher" else STUDENT_MENU,
                        label_visibility="collapsed")
        if st.button("Sign out", width="stretch"):
            for key in ("role", "name", "choice"):
                st.session_state.pop(key, None)
            st.rerun()

    hero(page)
    if page == TEACHER_MENU[0]:
        dashboard(role, student_id)
    elif page == TEACHER_MENU[1]:
        quiz_teacher() if role == "teacher" else quiz_student(student_id)
    elif page == TEACHER_MENU[2]:
        attendance_teacher() if role == "teacher" else attendance_student(student_id)
    elif page == TEACHER_MENU[3]:
        results_page(role, student_id)
    elif page == TEACHER_MENU[4]:
        files_page("material", "Course Material", role)
    elif page == TEACHER_MENU[5]:
        plan_page(role)
    elif page == TEACHER_MENU[6]:
        files_page("book", "Books", role)


main()
