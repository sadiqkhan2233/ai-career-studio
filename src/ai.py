import json
import os
import re
import streamlit as st
from groq import Groq

DEFAULT_MODEL = "openai/gpt-oss-120b"

def _client():
    key = None
    try:
        key = st.secrets.get("GROQ_API_KEY")
    except Exception:
        pass
    key = key or os.getenv("GROQ_API_KEY")
    if not key:
        raise RuntimeError("Groq API key is missing. Add GROQ_API_KEY in Streamlit Secrets or environment variables.")
    return Groq(api_key=key)

def _model():
    try:
        return st.secrets.get("GROQ_MODEL") or os.getenv("GROQ_MODEL") or DEFAULT_MODEL
    except Exception:
        return os.getenv("GROQ_MODEL") or DEFAULT_MODEL

def ask(prompt, system="You are a careful professional career-writing assistant."):
    try:
        response = _client().chat.completions.create(
            model=_model(),
            messages=[{"role":"system","content":system},{"role":"user","content":prompt}],
            temperature=0.2, max_tokens=3000)
        return response.choices[0].message.content or ""
    except Exception as exc:
        msg = str(exc)
        if "429" in msg or "rate_limit" in msg.lower():
            raise RuntimeError("Groq rate limit reached. Wait briefly and retry; avoid resubmitting the same long CV.") from exc
        raise RuntimeError("AI request failed: " + msg[:400]) from exc

def ask_json(prompt, system="Return valid JSON only. No Markdown fences."):
    raw = ask(prompt, system=system)
    raw = re.sub(r"^\s*```(?:json)?\s*|\s*```\s*$", "", raw, flags=re.I)
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        start, end = raw.find("{"), raw.rfind("}")
        if start >= 0 and end > start:
            try:
                return json.loads(raw[start:end+1])
            except json.JSONDecodeError:
                pass
        raise RuntimeError("AI returned unreadable structured data. Please retry with a shorter input.")

def extract_profile(cv_text):
    schema = '{"name":"","email":"","phone":"","location":"","linkedin":"","portfolio":"","github":"","headline":"","summary":"","education":[{"institution":"","degree":"","field":"","dates":"","grade":""}],"experience":[{"company":"","title":"","dates":"","responsibilities":"","achievements":""}],"skills":[],"certifications":[{"name":"","issuer":"","date":""}],"projects":[{"name":"","description":"","tools":"","link":""}],"languages":[],"awards":[]}'
    prompt = "Extract only explicitly stated facts. Use empty strings or arrays when unknown. Never infer or invent. Schema: " + schema + "\nCV TEXT:\n" + cv_text[:30000]
    return ask_json(prompt, "You extract resume facts conservatively. Never fabricate. Return JSON only.")

def analyze_job(description, title="", company=""):
    prompt = f"Analyze this job advertisement. Title: {title}. Company: {company}. Return JSON keys role_overview, required_qualifications, required_experience, technical_skills, soft_skills, responsibilities, keywords, preferred_qualifications. Use only supplied ad.\nJOB AD:\n{description[:18000]}"
    return ask_json(prompt, "You are a recruitment analyst. Use only supplied job description.")

def tailor_profile(profile, job_description, title="", company=""):
    payload = json.dumps(profile, ensure_ascii=False)[:18000]
    prompt = f"""Tailor this CV profile to the job description.
Return JSON keys: summary, skills_to_highlight (array), experience_rewrites (array of objects with original and suggested), projects_to_highlight (array), gaps (array), keywords_supported (array), confirmation_needed (array).
Use only profile facts. Never invent skills, employers, dates, degrees, achievements, numbers or results. Preserve factual meaning. Do not present inferred claims as facts.
TARGET TITLE: {title}
COMPANY: {company}
PROFILE JSON: {payload}
JOB DESCRIPTION: {job_description[:16000]}"""
    return ask_json(prompt, "You are an ethical CV tailoring specialist. Never fabricate or exaggerate credentials. Return JSON only.")

def improve_summary(profile, target=""):
    payload = json.dumps(profile, ensure_ascii=False)[:12000]
    return ask("Write a concise 3-4 line professional summary for target role '" + target + "' using only these facts. If information is insufficient, say what is missing. PROFILE: " + payload,
               "Write accurate, evidence-based CV summaries.")


def improve_bullet(profile, draft, target="", section="experience"):
    """Rewrite one user-supplied CV statement without adding unsupported facts."""
    facts = json.dumps({
        "headline": profile.get("headline", ""),
        "skills": profile.get("skills", []),
        "experience": profile.get("experience", []),
        "projects": profile.get("projects", []),
    }, ensure_ascii=False)[:7000]
    prompt = f"""Improve the user's CV statement for clarity, concise professional language and action-oriented wording.
Target role: {target or profile.get("headline", "Not specified")}
Section: {section}
User's original statement: {draft[:3000]}
Relevant profile facts: {facts}
Return:
- Improved version (one or two concise bullet points)
- What changed (brief)
- Facts the user should verify (brief)
Strict rules: preserve the original meaning; do not invent metrics, results, tools, skills, employers, dates or responsibilities. If the original is too vague, say what information is missing rather than guessing."""
    return ask(prompt, "You are an ethical CV editor. Never fabricate achievements or credentials. Be concise and evidence-based.")


def generate_cover_letter(profile, job_description, title="", company=""):
    """Draft a truthful, editable cover letter from profile facts and a job ad."""
    payload = json.dumps(profile, ensure_ascii=False)[:10000]
    prompt = f"""Write a tailored, professional cover letter of about 250-350 words.
Target title: {title or "Not specified"}
Company: {company or "Not specified"}
Candidate profile (source of truth): {payload}
Job advertisement: {job_description[:12000]}
Use only facts explicitly present in the candidate profile. Do not invent years of experience, achievements, metrics, employer knowledge, qualifications or skills. Do not claim the candidate meets a requirement unless the profile supports it. Where information is missing, use a neutral sentence or [add detail] placeholder. Include a clear opening, evidence-based fit, motivation linked only to the supplied job ad, and a polite close. Do not include a fabricated address or date."""
    return ask(prompt, "You write accurate, tailored job application letters. Never fabricate candidate facts.")
