import re

def keyword_alignment(profile, job_text):
    source = " ".join([
        str(profile.get("headline","")), str(profile.get("summary","")),
        " ".join(map(str, profile.get("skills",[]) or [])),
        " ".join(str(x) for x in profile.get("experience",[]) or []),
        " ".join(str(x) for x in profile.get("projects",[]) or []),
    ]).lower()
    words = sorted(set(w for w in re.findall(r"[a-zA-Z][a-zA-Z0-9+#.-]{2,}", job_text.lower())))
    matched = [w for w in words if re.search(r"(?<!\w)"+re.escape(w)+r"(?!\w)", source)]
    missing = [w for w in words if w not in matched]
    return {"matched":matched[:60],"missing":missing[:60],"coverage":round(len(matched)/max(1,len(words))*100)}

def quality_checks(profile):
    checks=[]
    for label,key in [("Full name","name"),("Professional email","email"),("Phone","phone"),("Location","location")]:
        checks.append((label, bool(str(profile.get(key,"")).strip())))
    checks += [
        ("Education or training",bool(profile.get("education") or profile.get("certifications"))),
        ("Skills listed",bool(profile.get("skills"))),
        ("Experience, projects or internships",bool(profile.get("experience") or profile.get("projects"))),
    ]
    return checks
