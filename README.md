# EduSync AI

A simple school portal built with Streamlit. Teachers and students get separate dashboards with:

- Online Quiz
- Attendance Report
- Result
- Course Material
- Weekly Plan
- Books

Only PDF and Word (.docx) files can be uploaded. Tables and reports download as PDF or Word.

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

Default teacher passcode: `teacher123`. Students sign in with their name.

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository and upload all files, keeping the `.streamlit` folder.
2. Go to https://share.streamlit.io and sign in with GitHub.
3. Click **Create app**, pick your repository, branch `main` and main file `app.py`.
4. Open **Advanced settings → Secrets** and add: `TEACHER_PASSCODE = "your-own-passcode"`.
5. Click **Deploy**.

## Good to know

- Data is stored in `data/edusync.db` (SQLite) and uploads in `data/uploads/`.
- On Streamlit Community Cloud this storage resets when the app restarts or is redeployed.
  For permanent storage, move the data to a free cloud database such as Supabase.
- Do not commit the `data/` folder to GitHub.
