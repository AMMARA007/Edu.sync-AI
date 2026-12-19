# EduSync AI

A simple school portal built with Streamlit, with separate Teacher, Student and Parent views.

**Classroom tools:** Online Quiz, Attendance Report, Result, Course Material, Weekly Plan, Books.
Only PDF and Word (.docx) files can be uploaded, and reports download as PDF or Word.

**Notice tools:**

1. Notice extraction with confirmation (paste text or upload PDF / Word, AI fills in the details, the teacher edits and confirms)
2. Deadline list sorted by days left, overdue and due-soon rows in colour
3. Clash detector (same-day deadlines, three or more deadlines in two days), plain Python
4. Revised notice comparison (date, room, instructions) followed by a new clash check
5. Ask the assistant, answers only from confirmed notices and shows the source notice
6. Plain English summaries of a notice and of what changed
7. Role views: Teacher (full), Student (deadlines, assistant, classroom tools), Parent (read-only)

## Project structure

```
edusync-ai/
├── app.py
├── requirements.txt
├── README.md
└── .streamlit/
    └── config.toml
```

## Run on your computer

```bash
pip install -r requirements.txt
streamlit run app.py
```

Default teacher passcode: `teacher123`. Students sign in with their name. Parents need no sign-in.

## AI setup (optional)

The AI features (extraction, assistant, summaries) use the Claude API. Without a key the app still works
and uses built-in rules instead, with a note on screen.

Create a file `.streamlit/secrets.toml` on your computer (never upload it to GitHub):

```toml
TEACHER_PASSCODE = "your-own-passcode"
ANTHROPIC_API_KEY = "sk-ant-..."
# AI_MODEL = "claude-haiku-5-5"   # optional, this is the default (fast and cheap)
```

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository and upload all files, keeping the `.streamlit` folder.
2. Go to https://share.streamlit.io and sign in with GitHub.
3. Click **Create app**, pick your repository, branch `main` and main file `app.py`.
4. Open **Advanced settings → Secrets** and paste the same three lines as above.
5. Click **Deploy**.

## Settings you can change (top of `app.py`)

- `SOON_DAYS = 2`: a task is "due soon" when it is due within this many days.
- `CLUSTER_DAYS = 2` and `CLUSTER_MIN = 3`: warn when 3 deadlines fall inside 2 days.
- `TIMEZONE = "Asia/Riyadh"`: decides what "today" means.

## Good to know

- Data is stored in `data/edusync.db` (SQLite) and uploads in `data/uploads/`.
- On Streamlit Community Cloud this storage resets when the app restarts or is redeployed.
  For permanent storage, move the data to a free cloud database such as Supabase.
- Do not commit the `data/` folder or `secrets.toml` to GitHub.
- Notices are shared by the whole class. There is no per-student or per-class filtering yet.
- Scanned PDFs (images of text) cannot be read. Paste the text instead.
