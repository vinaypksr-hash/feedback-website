# Student Feedback Form (minimal)

This repository contains two minimal demos for a Student Feedback Form:

- A Node/Express demo (if present) - previously created files may exist.
- A Python/Flask demo which serves the same feedback form and stores submissions to `submissions.json` or PostgreSQL.

How to run the Python/Flask app (PowerShell on Windows):

```powershell
cd 'C:\Users\s2991\OneDrive\Documents\CSS'
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python app.py
# open http://127.0.0.1:5000 in your browser
```

Notes:
- The Flask app stores feedback in `submissions.json` by default.
- PostgreSQL is supported when `DATABASE_URL` is set.
- `GET /api/health` reports whether JSON storage or PostgreSQL is currently healthy.
- If you prefer the Node version instead, run `npm install` and `npm start` in the repository root only if `package.json` and Node files exist.

PostgreSQL setup:

```powershell
$env:DATABASE_URL='postgresql://USERNAME:PASSWORD@HOST:5432/DATABASE_NAME'
python app.py
```

When `DATABASE_URL` is present, the app creates a `college_feedback_submissions` table automatically and stores new submissions there.

If you want to prepare the database manually first, run:

```sql
\i sql/feedback_portal_postgres.sql
```

The script is safe to run more than once and keeps already added data.

Publishing a static demo (free, via GitHub Pages):

1. The `docs/` folder contains a static-only version of the site that saves feedback to browser localStorage.
2. In your GitHub repository settings, enable Pages from the `main` branch and `/docs` folder.

Alternatively, you can host the `docs/` folder on Netlify, Vercel, or Cloudflare Pages as a static site.
