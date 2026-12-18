# AI Career Studio

A privacy-conscious AI-assisted CV creation and job-tailoring studio for students, graduates and experienced professionals in Pakistan and international job markets.

## Features
- Guided profile and CV creation with editable sections
- Import text-based PDF, DOCX and TXT resumes
- Analyze job descriptions and tailor wording using Groq
- Four design styles: Modern, Corporate, Academic and ATS Minimal
- PDF and editable DOCX export
- Optional photo support
- Explainable keyword alignment and quality checklist
- Session-only drafts; no account or permanent CV storage

## Deploy
1. Deploy this repository on Streamlit Community Cloud.
2. Add `GROQ_API_KEY` in App settings → Secrets.
3. Optionally set `GROQ_MODEL` (default: `llama-3.3-70b-versatile`).
4. Set the app entry point to `app.py`.

For local use: `pip install -r requirements.txt`, then `streamlit run app.py`.

## Privacy and limitations
Data remains in the active Streamlit session and is not saved to a database. Clear the session when finished and avoid shared devices for sensitive CVs. Text extraction does not OCR scanned PDFs. AI suggestions must be checked; the system must not invent qualifications, employers, dates, skills or metrics. Keyword matching is heuristic, not a validated ATS score or hiring probability. A photograph is optional and conventions vary by country/employer.

## Configuration
Secrets:
```toml
GROQ_API_KEY = "your-groq-api-key"
GROQ_MODEL = "llama-3.3-70b-versatile"
```
