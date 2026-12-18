# AI Career Studio

A privacy-conscious AI-assisted CV creation and job-application workspace for students, graduates and experienced professionals in Pakistan and international job markets.

## Features
- Guided CV profile creation and editing
- First-time onboarding checklist and profile completion indicator
- Import text-based PDF, DOCX and TXT resumes; extracted facts remain editable
- AI professional summary generation
- AI bullet/achievement wording assistant that preserves the user's supplied facts
- Job advertisement analysis and evidence-based CV tailoring recommendations
- Tailored cover letter generation with editable text and TXT download
- Four CV styles: Modern Professional, Corporate Executive, Academic / Fresh Graduate and Minimalist ATS-Friendly
- PDF and editable DOCX CV export
- Optional photo support
- Contact-field validation and final quality checklist
- Basic keyword overlap indicator with an explicit heuristic disclaimer
- Automated tests with GitHub Actions

## Deploy
1. Deploy this repository on Streamlit Community Cloud.
2. Add `GROQ_API_KEY` in App settings → Secrets.
3. Optionally set `GROQ_MODEL` (default: `openai/gpt-oss-120b`).
4. Set the app entry point to `app.py`.

Secrets example:
```toml
GROQ_API_KEY = "your-groq-api-key"
GROQ_MODEL = "openai/gpt-oss-120b"
```

## User workflow
1. Create a profile or import an existing CV.
2. Review and correct every extracted field.
3. Improve the summary and experience statements with the AI writing tools.
4. Paste a job advertisement and analyze/tailor the CV.
5. Generate and edit a tailored cover letter if needed.
6. Choose a design, preview, and download PDF/DOCX.
7. Complete the accuracy checklist and proofread the exported documents.

## Privacy and limitations
- No login, database or permanent server-side CV storage is configured. Drafts are held in Streamlit session memory and can be lost when a session resets. Download documents before leaving.
- Supabase is intentionally not required for this no-account version.
- Uploaded CVs and job descriptions are sent to Groq when AI extraction, analysis, rewriting or drafting is requested. Do not upload information you are not comfortable sending to the configured AI provider; review that provider's current data-use terms.
- Scanned PDFs without selectable text are not OCR-processed.
- AI suggestions are drafts. The app instructs the model not to invent qualifications, employers, dates, skills, achievements or metrics, but users must verify every claim.
- Keyword overlap is a simple heuristic, not a validated ATS score, hiring probability or guarantee of selection.
- A photo is optional; conventions vary by country, industry and employer.
- Generated cover letters may contain [add detail] placeholders that must be replaced before sending.

## Local development
```bash
pip install -r requirements.txt
streamlit run app.py
pytest -q
```
