# ATS Resume Assistant

A local Streamlit app for checking a resume against a job description and creating a resume draft.

## Features

- Compare a resume with a job description and show an ATS-style score, matching and missing keywords, and improvement suggestions.
- Upload resumes in PDF, DOCX, or TXT format.
- Create and download a resume draft as a DOCX file.
- Try the checker with the included sample resume and job description.

The score is a simple heuristic for guidance, not a guarantee of how a particular applicant tracking system will rank a resume. Resume drafts are generated locally from the information entered; no API key is required.

## Requirements

- Python 3.10 or later
- pip

## Run on Windows

Open PowerShell or Command Prompt in the project folder, then run:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python run_app.py
```

`run_app.py` starts the Streamlit server and opens the app in your browser. You can also double-click `start.bat` after installing the dependencies.

To start Streamlit directly instead, run:

```powershell
python -m streamlit run app.py
```

## Run on macOS or Linux

From the project folder:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python run_app.py
```

## Why not `python app.py`?

`app.py` defines a Streamlit interface. Streamlit apps must be started by Streamlit's runner, which creates the web server and renders the interface in a browser. Running `python app.py` directly does not start that server. Use `python run_app.py` for the convenience launcher, or `python -m streamlit run app.py`.

## Project files

- `app.py` — Streamlit interface and resume builder
- `ats_scoring.py` — resume/job-description scoring
- `resume_parser.py` — PDF, DOCX, and TXT text extraction
- `requirements.txt` — Python dependencies
- `sample_resume.txt`, `sample_job_description.txt` — sample inputs
- `run_app.py` — launcher that starts Streamlit and opens the browser

## Upload to GitHub

Create a GitHub repository, then from this project folder run:

```bash
git init
git add .
git commit -m "Add ATS Resume Assistant"
git branch -M main
git remote add origin https://github.com/<your-username>/<your-repository>.git
git push -u origin main
```

The `.gitignore` excludes local virtual environments and Python cache files. Do not upload `.venv` folders; GitHub users can recreate the environment using `requirements.txt`.
