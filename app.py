import json
import re
import streamlit as st
from PIL import Image
from src.parsing import extract_text
from src.ai import extract_profile, analyze_job, tailor_profile, improve_summary, improve_bullet, generate_cover_letter
from src.scoring import keyword_alignment, quality_checks
from src.documents import build_pdf, build_docx
from src.validation import validate_contact_details

st.set_page_config(page_title="AI Career Studio", page_icon="✦", layout="wide", initial_sidebar_state="expanded")

DEFAULT_PROFILE={"name":"","email":"","phone":"","location":"","linkedin":"","portfolio":"","github":"","headline":"","summary":"","education":[],"experience":[],"skills":[],"certifications":[],"projects":[],"languages":[],"awards":[],"interests":[]}

def init_state():
    if "profile" not in st.session_state: st.session_state.profile=DEFAULT_PROFILE.copy()
    if "job_text" not in st.session_state: st.session_state.job_text=""
    if "job_analysis" not in st.session_state: st.session_state.job_analysis=None
    if "tailored" not in st.session_state: st.session_state.tailored=None
    if "photo_bytes" not in st.session_state: st.session_state.photo_bytes=None
    if "template" not in st.session_state: st.session_state.template="Modern Professional"
    if "accent" not in st.session_state: st.session_state.accent="Blue"

init_state()
if st.session_state.template == "Modern Two-Column":
    st.session_state.template = "Modern Professional"
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@600;700;800&display=swap');
html,body,[class*="css"]{font-family:'DM Sans',sans-serif}
.block-container{padding-top:1.5rem;max-width:1250px}
.hero{background:linear-gradient(115deg,#14284b,#3157d5);padding:30px 34px;border-radius:20px;color:white;margin-bottom:20px}
.hero h1{font-family:Manrope,sans-serif;font-size:34px;margin:0 0 8px 0;color:white}
.hero p{color:#e4eaff;margin:0;font-size:15px}
.kpi{background:white;border:1px solid #e6eaf2;border-radius:15px;padding:17px}
.kpi b{font-size:25px;color:#203864}
div[data-testid="stMetric"]{background:white;border:1px solid #e6eaf2;padding:15px;border-radius:14px}
.stButton>button{border-radius:10px;font-weight:600}
section[data-testid="stSidebar"]{background:#f0f3f9}
</style>
""",unsafe_allow_html=True)

with st.sidebar:
    st.markdown("## ✦ Career Studio")
    st.caption("Your AI-powered CV workspace")
    pages=["Overview","Create / Edit CV","Import Existing CV","Job Match & Tailoring","Design & Export","Quality Review"]
    default_page=st.session_state.pop("nav_target","Overview")
    page=st.radio("WORKSPACE",pages,index=pages.index(default_page) if default_page in pages else 0,label_visibility="visible")
    st.divider()
    st.caption("Draft status")
    st.write("Profile sections:",sum(bool(st.session_state.profile.get(k)) for k in ["name","summary","education","experience","skills","projects","certifications"]),"/ 7")
    if st.button("Clear current session",use_container_width=True):
        st.session_state.confirm_clear_session = True
    if st.session_state.get("confirm_clear_session", False):
        st.warning("This will permanently clear the draft in this browser session. This cannot be undone.")
        confirm_col, cancel_col = st.columns(2)
        if confirm_col.button("Yes, clear draft", type="primary", use_container_width=True):
            for key in list(st.session_state.keys()):
                if key not in ["confirm_clear_session"]:
                    del st.session_state[key]
            st.rerun()
        if cancel_col.button("Cancel", use_container_width=True):
            st.session_state.confirm_clear_session = False
            st.rerun()
    st.caption("Your draft stays in this active session only.")

def to_list(text):
    return [x.strip() for x in text.splitlines() if x.strip()]

def parse_records(text, fields):
    result=[]
    for line in to_list(text):
        bits=[x.strip() for x in line.split("|")]
        item={field:(bits[i] if i<len(bits) else "") for i,field in enumerate(fields)}
        result.append(item)
    return result

def show_hero(title,subtitle):
    st.markdown(f'<div class="hero"><h1>{title}</h1><p>{subtitle}</p></div>',unsafe_allow_html=True)

def text_of(key):
    value=st.session_state.profile.get(key,[])
    if isinstance(value,list): return "\n".join(str(x) for x in value)
    return str(value or "")

def profile_completion(profile):
    """Return completed profile sections and a percentage for the onboarding guide."""
    sections = [
        ("Personal details", bool(profile.get("name") and (profile.get("email") or profile.get("phone")))),
        ("Professional summary", bool(profile.get("summary"))),
        ("Education", bool(profile.get("education"))),
        ("Experience or projects", bool(profile.get("experience") or profile.get("projects"))),
        ("Skills", bool(profile.get("skills"))),
        ("Certifications", bool(profile.get("certifications"))),
        ("Links or languages", bool(profile.get("linkedin") or profile.get("portfolio") or profile.get("github") or profile.get("languages"))),
    ]
    completed = sum(1 for _, done in sections if done)
    return sections, completed, round(completed / len(sections) * 100)

if page=="Overview":
    show_hero("Build a CV that moves your career forward.","Create, improve and tailor a professional CV for Pakistan and global opportunities.")
    p=st.session_state.profile
    sections, completed, completion_pct = profile_completion(p)
    c1,c2,c3=st.columns(3)
    c1.metric("Profile name",p.get("name") or "Not added")
    c2.metric("Skills added",len(p.get("skills",[]) or []))
    c3.metric("Target job",st.session_state.get("target_title","Not set"))
    st.subheader("Your first-CV checklist")
    st.caption("Complete these steps in order. You can skip sections that do not apply to your background.")
    st.progress(completion_pct / 100, text=f"Profile completion · {completed} of {len(sections)} sections ({completion_pct}%)")
    checklist_col, next_col = st.columns([1.35, 1])
    with checklist_col:
        for label, done in sections:
            st.write(("✅ " if done else "○ ") + label)
    with next_col:
        if completed < len(sections):
            st.info("Recommended next step: complete your profile. You can return to this dashboard at any time.")
            if st.button("Continue building my CV",type="primary",use_container_width=True):
                st.session_state.nav_target="Create / Edit CV"; st.rerun()
        elif not st.session_state.get("job_text"):
            st.success("Your core profile is ready. Add a job advertisement to tailor it.")
            if st.button("Find my job match",type="primary",use_container_width=True):
                st.session_state.nav_target="Job Match & Tailoring"; st.rerun()
        else:
            st.success("Your profile and job description are ready for the next stage.")
            if st.button("Review design and export",type="primary",use_container_width=True):
                st.session_state.nav_target="Design & Export"; st.rerun()
    st.divider()
    st.subheader("Choose where to start")
    a,b,c=st.columns(3)
    with a:
        st.markdown("### ✍️ Create your CV")
        st.write("Build a structured profile with education, experience, skills and projects.")
        if st.button("Create / edit profile",use_container_width=True): st.session_state.nav_target="Create / Edit CV"; st.rerun()
    with b:
        st.markdown("### 📄 Import an existing CV")
        st.write("Extract information from PDF, DOCX or TXT, then check every field.")
        if st.button("Import a CV",use_container_width=True): st.session_state.nav_target="Import Existing CV"; st.rerun()
    with c:
        st.markdown("### 🎯 Tailor to a job")
        st.write("Analyze a job advertisement and adapt your CV without inventing claims.")
        if st.button("Analyze a job",use_container_width=True): st.session_state.nav_target="Job Match & Tailoring"; st.rerun()
    st.subheader("Your complete workflow")
    workflow = [
        ("1. Build or import", "Add your personal details, education, experience and skills."),
        ("2. Add a target role", "Paste the job description and identify the role and employer."),
        ("3. Tailor with AI", "Review suggested wording and verify every factual claim."),
        ("4. Design your CV", "Choose a template and preview the document."),
        ("5. Review and export", "Run the quality checklist, then download PDF and DOCX."),
    ]
    for title, detail in workflow:
        st.markdown(f"**{title}**  ·  {detail}")
    st.info("No login or database is used in this version. Your draft is held in Streamlit session memory and may disappear when the session resets. Download your CV before ending the session.")
elif page=="Create / Edit CV":
    show_hero("Your professional story","Complete the sections that apply. Skip anything that is not relevant; you can edit everything later.")
    p=st.session_state.profile
    with st.form("profile_form"):
        st.subheader("1 · Personal information")
        a,b=st.columns(2)
        name=a.text_input("Full name",p.get("name",""))
        email=b.text_input("Professional email",p.get("email",""))
        phone=a.text_input("Phone with country code",p.get("phone",""))
        location=b.text_input("City and country",p.get("location",""))
        headline=st.text_input("Professional headline / target title",p.get("headline",""))
        a,b,c=st.columns(3)
        linkedin=a.text_input("LinkedIn URL",p.get("linkedin",""))
        portfolio=b.text_input("Portfolio URL",p.get("portfolio",""))
        github=c.text_input("GitHub URL",p.get("github",""))
        st.divider()
        st.subheader("2 · Professional summary")
        summary=st.text_area("Current summary (you can generate an AI draft below)",p.get("summary",""),height=100)
        st.divider()
        st.subheader("3 · Education")
        st.caption("One record per line: Degree | Institution | Dates | Grade / CGPA | Major")
        education=st.text_area("Education records", "\n".join(" | ".join(str(x.get(k,"")) for k in ["degree","institution","dates","grade","field"]) for x in p.get("education",[]) if isinstance(x,dict)),height=100)
        st.divider()
        st.subheader("4 · Experience / internships")
        st.caption("One record per line: Job title | Company | Dates | Responsibilities | Achievements. Do not add results you cannot verify.")
        experience=st.text_area("Experience records","\n".join(" | ".join(str(x.get(k,"")) for k in ["title","company","dates","responsibilities","achievements"]) for x in p.get("experience",[]) if isinstance(x,dict)),height=140)
        st.divider()
        st.subheader("5 · Skills")
        skills=st.text_area("One skill per line",text_of("skills"),height=90)
        st.divider()
        st.subheader("6 · Certifications and training")
        st.caption("One record per line: Certificate | Issuer | Date")
        certifications=st.text_area("Certifications","\n".join(" | ".join(str(x.get(k,"")) for k in ["name","issuer","date"]) for x in p.get("certifications",[]) if isinstance(x,dict)),height=90)
        st.divider()
        st.subheader("7 · Projects")
        st.caption("One record per line: Project | Description | Tools | Link")
        projects=st.text_area("Projects","\n".join(" | ".join(str(x.get(k,"")) for k in ["name","description","tools","link"]) for x in p.get("projects",[]) if isinstance(x,dict)),height=110)
        languages=st.text_area("Languages (one per line)",text_of("languages"),height=70)
        awards=st.text_area("Awards / volunteering / memberships (one per line)",text_of("awards"),height=70)
        interests=st.text_area("Professional interests (one per line)",text_of("interests"),height=60,help="Optional: e.g. Financial analysis, investment research, audit and assurance, AI in finance.")
        submitted=st.form_submit_button("Save profile",type="primary",use_container_width=True)
    if submitted:
        validation_errors=validate_contact_details(email,phone,linkedin,portfolio,github)
        if validation_errors:
            for message in validation_errors:
                st.error(message)
        else:
            st.session_state.profile={"name":name,"email":email,"phone":phone,"location":location,"headline":headline,"linkedin":linkedin,"portfolio":portfolio,"github":github,"summary":summary,
              "education":parse_records(education,["degree","institution","dates","grade","field"]),
              "experience":parse_records(experience,["title","company","dates","responsibilities","achievements"]),
              "skills":to_list(skills),"certifications":parse_records(certifications,["name","issuer","date"]),
              "projects":parse_records(projects,["name","description","tools","link"]),"languages":to_list(languages),"awards":to_list(awards),"interests":to_list(interests)}
            st.success("Your profile has been saved in this session.")
    p=st.session_state.profile
    if p.get("name") or p.get("education"):
        if st.button("Generate professional summary with AI"):
            try:
                with st.spinner("Writing an evidence-based summary..."):
                    st.session_state.summary_suggestion=improve_summary(p,p.get("headline",""))
                st.success("AI summary draft generated. Review it before using it.")
                st.write(st.session_state.summary_suggestion)
                if st.button("Apply this summary"):
                    st.session_state.profile["summary"]=st.session_state.summary_suggestion
                    st.rerun()
            except Exception as e: st.error(str(e))
    st.divider()
    st.subheader("AI writing assistant")
    st.caption("Improve wording while keeping your original facts. Review the result carefully; AI must not invent achievements.")
    bullet_draft=st.text_area("Paste one responsibility or achievement to improve",key="bullet_draft",height=100,placeholder="Example: Prepared monthly reports and checked invoices...")
    target_for_bullet=st.text_input("Target role for this wording",value=st.session_state.get("target_title",p.get("headline","")),key="bullet_target")
    if st.button("Improve this CV statement with AI",type="primary",key="improve_bullet_button"):
        if not bullet_draft.strip():
            st.warning("Enter a responsibility or achievement first.")
        else:
            try:
                with st.spinner("Improving clarity without adding unsupported facts..."):
                    st.session_state.bullet_suggestion=improve_bullet(st.session_state.profile,bullet_draft,target_for_bullet)
            except Exception as e:
                st.error(str(e))
    if st.session_state.get("bullet_suggestion"):
        st.markdown("**Suggested wording — review before using:**")
        st.write(st.session_state.bullet_suggestion)
    st.caption("Tip: For multiple entries, add one entry per line using the field order shown above.")
elif page=="Import Existing CV":
    show_hero("Bring your existing CV","Upload a text-based PDF, Word document or plain-text CV. Extracted details remain editable.")
    upload=st.file_uploader("Choose your CV",type=["pdf","docx","txt"],help="Maximum file size: 10 MB. Scanned PDFs without selectable text are not OCR-processed.")
    if upload and st.button("Extract CV information",type="primary"):
        try:
            with st.spinner("Reading document and extracting facts..."):
                raw=extract_text(upload)
                extracted=extract_profile(raw)
            for key in DEFAULT_PROFILE:
                if key not in extracted: extracted[key]=DEFAULT_PROFILE[key]
            st.session_state.profile=extracted
            st.success("Information extracted. Review and correct it in Create / Edit CV.")
            st.json(extracted)
        except Exception as e: st.error(str(e))
    st.subheader("Paste CV text instead")
    pasted=st.text_area("CV text",height=180,placeholder="Paste the content of your CV here...")
    if st.button("Extract from pasted text"):
        if not pasted.strip(): st.warning("Paste some CV text first.")
        else:
            try:
                with st.spinner("Extracting facts..."):
                    extracted=extract_profile(pasted[:30000])
                for key in DEFAULT_PROFILE:
                    if key not in extracted: extracted[key]=DEFAULT_PROFILE[key]
                st.session_state.profile=extracted
                st.success("Extracted profile loaded. Open Create / Edit CV to review.")
            except Exception as e: st.error(str(e))
elif page=="Job Match & Tailoring":
    show_hero("Understand the role. Tailor your evidence.","Compare your real experience with the job advertisement. Suggestions are not permission to invent credentials.")
    p=st.session_state.profile
    if not p.get("name") and not p.get("skills"): st.warning("Start by creating or importing your CV profile.")
    a,b=st.columns(2)
    with a: target=st.text_input("Target job title",st.session_state.get("target_title",""))
    with b: company=st.text_input("Target company",st.session_state.get("target_company",""))
    st.session_state.target_title=target; st.session_state.target_company=company
    job_upload=st.file_uploader("Or upload job advertisement (PDF / DOCX / TXT)",type=["pdf","docx","txt"],key="job_upload")
    if job_upload:
        try: st.session_state.job_text=extract_text(job_upload)
        except Exception as e: st.error(str(e))
    job_text=st.text_area("Paste job description",st.session_state.job_text,height=220,placeholder="Paste the complete job description here...")
    st.session_state.job_text=job_text
    x,y=st.columns(2)
    with x:
        if st.button("Analyze job requirements",type="primary",use_container_width=True):
            if not job_text.strip(): st.warning("Add a job description first.")
            else:
                try:
                    with st.spinner("Analyzing qualifications, skills and responsibilities..."):
                        st.session_state.job_analysis=analyze_job(job_text,target,company)
                    st.success("Job analysis complete.")
                except Exception as e: st.error(str(e))
    with y:
        if st.button("Tailor my CV",use_container_width=True):
            if not job_text.strip(): st.warning("Add a job description first.")
            elif not (p.get("name") or p.get("skills") or p.get("experience")): st.warning("Complete your CV profile first.")
            else:
                try:
                    with st.spinner("Comparing your profile with the role..."):
                        st.session_state.tailored=tailor_profile(p,job_text,target,company)
                    st.success("Tailoring suggestions are ready. Review every change before applying.")
                except Exception as e: st.error(str(e))
    if st.session_state.job_analysis:
        st.subheader("Job requirements report")
        st.json(st.session_state.job_analysis)
    if st.session_state.tailored:
        st.subheader("Tailoring recommendations")
        st.json(st.session_state.tailored)
        suggestion=st.session_state.tailored.get("summary","")
        if suggestion and st.button("Apply suggested summary to my profile"):
            st.session_state.profile["summary"]=suggestion
            st.success("Summary updated. Review it in Create / Edit CV.")
    if job_text and p.get("name"):
        st.divider()
        st.subheader("Tailored cover letter")
        st.caption("Generate an editable draft based only on your profile and the supplied job advertisement.")
        if st.button("Generate cover letter with AI",key="generate_cover_letter"):
            try:
                with st.spinner("Drafting your evidence-based cover letter..."):
                    st.session_state.cover_letter=generate_cover_letter(p,job_text,target,company)
                st.session_state.cover_letter_editor=st.session_state.cover_letter
            except Exception as e:
                st.error(str(e))
        if st.session_state.get("cover_letter"):
            st.text_area("Review and edit your cover letter",key="cover_letter_editor",height=320)
            letter=st.session_state.get("cover_letter_editor",st.session_state.cover_letter)
            st.download_button("Download cover letter (TXT)",letter.encode("utf-8"),file_name="cover_letter.txt",mime="text/plain",key="download_cover_letter")
            st.caption("Replace any [add detail] placeholders and verify every statement before sending.")
    if job_text:
        report=keyword_alignment(p,job_text)
        st.subheader("Basic keyword alignment")
        st.metric("Keyword coverage (heuristic)",str(report["coverage"])+"%")
        st.caption("This is a simple text overlap indicator, not a validated ATS score or hiring probability.")
        with st.expander("Matched keywords"): st.write(", ".join(report["matched"]) or "None found")
        with st.expander("Other job-description keywords"): st.write(", ".join(report["missing"]) or "None")
elif page=="Design & Export":
    show_hero("Design your next opportunity","Choose a refined CV layout, select an accent color, add an optional headshot and export polished PDF or Word files.")
    p=st.session_state.profile
    if not p.get("name"): st.warning("Add your name and profile information before exporting.")
    a,b=st.columns(2)
    with a:
        template=st.selectbox("CV template",["Modern Professional","Corporate Executive","Academic / Fresh Graduate","Minimalist ATS-Friendly"],index=["Modern Professional","Corporate Executive","Academic / Fresh Graduate","Minimalist ATS-Friendly"].index(st.session_state.template))
        st.session_state.template=template
    with b:
        accent=st.selectbox("Accent color",["Blue","Navy","Teal","Burgundy","Black"],index=["Blue","Navy","Teal","Burgundy","Black"].index(st.session_state.accent))
        st.session_state.accent=accent
    st.info("Modern Professional uses a polished header with an aligned photo and balanced single-column sections; Corporate Executive uses a premium serif style; Academic / Fresh Graduate prioritizes education and projects; ATS Minimal uses a simple single-column layout. The photo is optional and is excluded from ATS Minimal.")
    photo_file=st.file_uploader("Add your profile photo (optional · JPG / PNG)",type=["jpg","jpeg","png"],key="photo_upload")
    if photo_file:
        data=photo_file.getvalue()
        if len(data)>5*1024*1024: st.error("Photo exceeds 5 MB.")
        else:
            try:
                im=Image.open(photo_file); im.verify()
                st.session_state.photo_bytes=data
                st.image(data,width=130,caption="Optional CV photo")
            except Exception: st.error("Invalid image file.")
    if st.session_state.photo_bytes and st.button("Remove photo"):
        st.session_state.photo_bytes=None; st.rerun()
    st.subheader("Layout preview")
    st.caption("This quick preview shows your content. Download the PDF or DOCX to see the complete selected design.")
    st.markdown("### "+(p.get("name") or "Your Name"))
    st.write(" · ".join(str(p.get(k,"")) for k in ["headline","email","phone","location"] if p.get(k)))
    if p.get("summary"): st.markdown("**Professional Summary**"); st.write(p["summary"])
    for key,label in [("education","Education"),("experience","Experience"),("skills","Skills"),("projects","Projects"),("certifications","Certifications")]:
        vals=p.get(key,[])
        if vals:
            st.markdown("**"+label+"**")
            for v in vals:
                if isinstance(v,dict): st.write(" | ".join(str(x) for x in v.values() if x))
                else: st.write(v)
    if p.get("name"):
        try:
            pdf=build_pdf(p,template,accent,st.session_state.photo_bytes)
            docx=build_docx(p,template,accent,st.session_state.photo_bytes)
            slug=re.sub(r"[^a-zA-Z0-9]+","_",p.get("name","CV")).strip("_") or "CV"
            a,b=st.columns(2)
            a.download_button("Download PDF",pdf,file_name=slug+"_CV.pdf",mime="application/pdf",type="primary",use_container_width=True)
            b.download_button("Download editable DOCX",docx,file_name=slug+"_CV.docx",mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)
        except Exception as e: st.error("Export failed: "+str(e))
    st.caption("Photo rules vary by country and employer. A photo is optional; the minimalist design is intended to be simpler for ATS parsing.")
elif page=="Quality Review":
    show_hero("Review before you apply","Run a final completeness and keyword check. You remain responsible for verifying every factual statement.")
    p=st.session_state.profile
    st.subheader("Profile completeness")
    checks=quality_checks(p)
    passed=sum(1 for _,ok in checks if ok)
    st.progress(passed/max(1,len(checks)))
    for label,ok in checks:
        st.write(("✅ " if ok else "⚠️ ")+label+(" — present" if ok else " — consider adding if relevant"))
    st.subheader("Evidence and accuracy checklist")
    for item in ["Names, contact details and URLs are correct.","All dates and employer / institution names are accurate.","Every listed skill can be supported by real experience or training.","Achievements and numerical results are verifiable.","AI rewrites preserve the original meaning.","The CV is tailored to the actual job advertisement.","The selected layout is readable and has no unintended blank pages."]:
        st.checkbox(item,key="review_"+str(abs(hash(item))))
    if st.session_state.job_text:
        report=keyword_alignment(p,st.session_state.job_text)
        st.metric("Keyword overlap indicator",str(report["coverage"])+"%")
        st.caption("Heuristic text comparison only. It does not represent an employer's ATS score or selection probability.")
    st.info("ATS compatibility cannot guarantee selection or an interview. Proofread your final exported PDF and DOCX before sending.")
