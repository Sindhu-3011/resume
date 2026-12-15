# Resume Profile Manager

A Flask web app for uploading, parsing, and managing candidate resume profiles. Upload PDF or DOCX resumes, auto-extract structured data (name, contact info, skills, experience, education), manage job descriptions, and compare candidates against JD requirements with a match score.

## Features

- **Resume Upload** — Upload PDF and DOCX files; raw originals are preserved
- **Auto-Parsing** — Extracts name, email, phone, LinkedIn, location, summary, skills, experience, education, certifications, and projects
- **Resume Intelligence (AI parsing)** — Uses the OpenAI (ChatGPT) API (default `gpt-4o-mini`) to intelligently extract data, with special handling for 2-column layouts
- **2-Column Layout Support** — Intelligently handles multi-column resume formats by using the LLM to clean up mixed sections
- **Smart Section Cleanup** — Removes personal info fields mixed into education/experience sections from PDF extraction artifacts
- **Export Options** — Download resume as PDF or extract data as JSON
- **Optional OCR** — Falls back to EasyOCR for image-based or scanned PDFs
- **Profile Management** — View, edit, and delete parsed profiles; public URLs via slugs
- **Skill Normalization** — Skills are tokenized into a separate `resume_skill` table for filtering
- **Role Groups** — Browse profiles grouped by job title/role
- **Job Description (JD) Management** — Add and manage JDs with skills, requirements, and keywords
- **Resume vs JD Matching** — Score a resume against a JD based on skills, experience, and keywords
- **Dashboard** — Overview stats and recently uploaded resumes
- **Bulk Compare** — Compare multiple resumes against a JD at once

## Tech Stack

| Layer | Library |
|---|---|
| Web framework | Flask |
| Database | PostgreSQL (psycopg2) |
| PDF extraction | PyPDF2, pdfplumber, PyMuPDF |
| DOCX extraction | python-docx |
| OCR (optional) | EasyOCR + PyMuPDF |
| AI parsing / matching | OpenAI API (`gpt-4o-mini` by default, configurable) |
| Config | python-dotenv |

## Prerequisites

- Python 3.10+
- PostgreSQL 13+ running locally (or a remote instance)
- An [OpenAI API key](https://platform.openai.com/api-keys) — needed for the "Resume Intelligence" AI parse mode and AI matching

## Setup

### 1. Clone and create a virtual environment

```bash
git clone <repo-url>
cd resume_profile_saved_list
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
```

### 2. Install dependencies

Install all dependencies from `requirements.txt`:

```bash
pip install -r requirements.txt
```

This includes:
- Flask web framework
- PostgreSQL driver (psycopg2)
- PDF processing (PyPDF2, pdfplumber, PyMuPDF)
- Document support (python-docx)
- PDF generation (reportlab)
- Configuration (python-dotenv)

**Optional** — For OCR support on scanned/image-based PDFs:

```bash
pip install easyocr
```

The AI features call the OpenAI API over HTTPS using only the standard library, so no extra
Python package is required for them.

### 3. Configure the OpenAI API

The "Resume Intelligence" parse mode, AI matching, interview questions and transcript analysis
all use the OpenAI (ChatGPT) API. Quick Parse (the regex-based parser) works without it.

1. Create an API key at <https://platform.openai.com/api-keys>
2. Put it in `.env` as `OPENAI_API_KEY` (see below). Never commit `.env`.

Every call is logged to `app.log` (`OpenAI request` / `OpenAI response` lines with model, token
usage and timing).

### 4. Configure the database connection

A `.env` file is provided with defaults. Edit it if needed:

```env
DATABASE_URL=postgresql://postgres:postgres@localhost:5432/resume_profiles
SECRET_KEY=your-secret-key-here

# OpenAI (ChatGPT) API settings — see the env table below for all OPENAI_* options
OPENAI_API_KEY=sk-...
OPENAI_BASE_URL=https://api.openai.com/v1
OPENAI_MODEL=gpt-4o-mini
OPENAI_TIMEOUT=60
```

**Note:** For o-series / gpt-5 models set `OPENAI_TEMPERATURE=` (blank) — they only accept the default.

### 5. Create the database

```bash
python create_db.py
```

This connects to the default `postgres` database and creates `resume_profiles` if it does not exist.

### 6. Create tables

Connect to `resume_profiles` and run the SQL file:

```bash
psql -U postgres -d resume_profiles -f create_tables.sql
```

Or open `create_tables.sql` in DBeaver / psql and execute it manually.

### 7. (Optional) Seed sample data

```bash
psql -U postgres -d resume_profiles -f populate.sql
```

## Running the App

```bash
python app.py
```

The app starts on `http://127.0.0.1:5001` in debug mode.

## New in Latest Version

### Export & Download Features
- **Download as PDF** — Generate a formatted PDF from parsed resume data
- **Extract as JSON** — Export all resume data as a JSON file for portability/automation

### Improved Parsing for 2-Column PDFs
- Intelligent section separation using the LLM
- Removes mixed-in personal information fields
- Properly extracts education details from complex layouts
- Cleans up LinkedIn URL fragments

### Better Data Integrity
- Smart cleanup of extracted resume sections
- Handles wrapped URLs in multi-column layouts
- Removes personal info labels from education/experience sections

## Project Structure

```
.
├── app.py                  # Flask application — routes, parsing, DB logic
├── create_db.py            # One-time script to create the PostgreSQL database
├── create_tables.sql       # DDL — creates resume, resume_skill, schema_version tables
├── populate.sql            # Optional seed data
├── templates/              # Jinja2 HTML templates
│   ├── base.html
│   ├── dashboard.html
│   ├── upload_files.html
│   ├── profile_list.html
│   ├── profile.html
│   ├── edit.html
│   ├── groups.html
│   ├── jd_management.html
│   ├── jd_form.html
│   ├── jd_detail.html
│   ├── compare_select.html
│   └── compare_result.html
├── static/
│   └── styles.css
└── uploads/                # Uploaded resume files (gitignored in practice)
    └── raw/                # Original raw uploads + _meta.json index
```

## Key Routes

| Route | Description |
|---|---|
| `/` | Home (redirects to dashboard) |
| `/dashboard` | Overview stats and recent uploads |
| `/upload-files` | Upload one or more PDF/DOCX resumes |
| `/profiles` | List all parsed profiles |
| `/profile/<id>` | Profile detail view |
| `/edit/<id>` | Edit a profile |
| `/groups` | Browse profiles grouped by role |
| `/jd-management` | List all job descriptions |
| `/jd/add` | Add a new JD |
| `/compare/<resume_id>/<jd_id>` | Match score: resume vs JD |
| `/api/parse-resume` | JSON API — parse a resume file |
| `/api/resume` | JSON API — fetch a stored resume |

## Environment Variables

| Variable | Default | Description |
|---|---|---|
| `DATABASE_URL` | `postgresql://postgres:postgres@localhost:5432/resume_profiles` | PostgreSQL connection string |
| `SECRET_KEY` | `resume-profile-secret-key` | Flask session secret |
| `OPENAI_API_KEY` | _(required)_ | OpenAI API key |
| `OPENAI_BASE_URL` | `https://api.openai.com/v1` | API base URL (any OpenAI-compatible server) |
| `OPENAI_MODEL` | `gpt-4o-mini` | Model for all LLM calls |
| `OPENAI_VISION_MODEL` / `OPENAI_EMBEDDING_MODEL` | _(OPENAI_MODEL)_ / `text-embedding-3-small` | Vision + embedding models |
| `OPENAI_TIMEOUT`, `OPENAI_MAX_RETRIES`, `OPENAI_TEMPERATURE`, `OPENAI_MAX_TOKENS_PARAM`, `OPENAI_MAX_TOKENS_FLOOR`, `OPENAI_REASONING_EFFORT`, `OPENAI_ORG_ID`, `OPENAI_PROJECT_ID` | see `.env` | Tuning knobs |
| `LLM_BUDGET_SECS` | `500` | Per-resume AI-fallback time budget |

## Database Schema

```
resume          — one row per candidate profile
resume_skill    — normalised skills (many-to-one → resume)
job_description — JDs created via the UI (created on first use)
schema_version  — tracks migration version
```
