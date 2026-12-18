from io import BytesIO
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Image
from reportlab.lib.units import mm
from xml.sax.saxutils import escape
from PIL import Image as PILImage

ACCENTS={"Navy":"203864","Blue":"3157D5","Teal":"147D78","Burgundy":"7A2945","Black":"222222"}
SECTION_NAMES={"summary":"Professional Summary","experience":"Experience","education":"Education","skills":"Skills","projects":"Projects","certifications":"Certifications","languages":"Languages","awards":"Awards"}

def _list(profile,key):
    value=profile.get(key,[])
    if isinstance(value,list): return value
    return [value] if value else []

def _items(profile,key):
    if key=="summary":
        return [str(profile.get("summary",""))] if profile.get("summary") else []
    if key=="skills":
        return [", ".join(str(x) for x in _list(profile,key) if x)] if _list(profile,key) else []
    result=[]
    for item in _list(profile,key):
        if isinstance(item,dict):
            heading=item.get("title") or item.get("degree") or item.get("name") or item.get("company") or item.get("institution") or ""
            details=[heading,item.get("company") if heading!=item.get("company") else "",item.get("institution"),item.get("dates"),item.get("issuer"),item.get("field")]
            line=" | ".join(str(x) for x in details if x)
            body=item.get("responsibilities") or item.get("achievements") or item.get("description") or item.get("tools") or ""
            result.append((line+"\n"+str(body)).strip())
        elif item:
            result.append(str(item))
    return result

def build_docx(profile, template="Modern Professional", accent="Blue", photo=None):
    doc=Document()
    sec=doc.sections[0]
    sec.top_margin=Inches(.55); sec.bottom_margin=Inches(.55); sec.left_margin=Inches(.7); sec.right_margin=Inches(.7)
    color=ACCENTS.get(accent,"3157D5")
    if template=="Minimalist ATS-Friendly": color=ACCENTS["Black"]
    if template=="Corporate Executive": color=ACCENTS["Navy"]
    font_name={"Modern Professional":"Aptos","Corporate Executive":"Georgia","Academic / Fresh Graduate":"Calibri","Minimalist ATS-Friendly":"Arial"}.get(template,"Aptos")
    normal=doc.styles["Normal"]; normal.font.name=font_name; normal.font.size=Pt(8.5 if template=="Minimalist ATS-Friendly" else 9)
    normal.font.color.rgb=RGBColor(40,48,62)
    p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(2)
    r=p.add_run(profile.get("name") or "Your Name"); r.bold=True; r.font.name=font_name; r.font.size=Pt(20 if template=="Corporate Executive" else 21 if template=="Minimalist ATS-Friendly" else 23); r.font.color.rgb=RGBColor.from_string(color)
    contact=" | ".join(str(profile.get(k,"")).strip() for k in ["headline","email","phone","location"] if profile.get(k))
    if contact: doc.add_paragraph(contact)
    links=" | ".join(str(profile.get(k,"")).strip() for k in ["linkedin","portfolio","github"] if profile.get(k))
    if links: doc.add_paragraph(links)
    if photo:
        try: doc.add_picture(BytesIO(photo),width=Inches(.85))
        except Exception: pass
    order=["summary","experience","education","skills","projects","certifications","languages","awards"]
    if template=="Academic / Fresh Graduate": order=["summary","education","projects","experience","skills","certifications","languages","awards"]
    for key in order:
        items=_items(profile,key)
        if not items: continue
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(8); p.paragraph_format.space_after=Pt(3)
        r=p.add_run(SECTION_NAMES[key].upper()); r.bold=True; r.font.size=Pt(10); r.font.color.rgb=RGBColor.from_string(color)
        for item in items:
            p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(3)
            for i,line in enumerate(str(item).splitlines()):
                if i: p.add_run().add_break()
                p.add_run(line)
    out=BytesIO(); doc.save(out); return out.getvalue()

def build_pdf(profile, template="Modern Professional", accent="Blue", photo=None):
    effective_accent="Black" if template=="Minimalist ATS-Friendly" else "Navy" if template=="Corporate Executive" else accent
    accent_color=colors.HexColor("#"+ACCENTS.get(effective_accent,"3157D5"))
    out=BytesIO()
    doc=SimpleDocTemplate(out,pagesize=A4,rightMargin=17*mm,leftMargin=17*mm,topMargin=14*mm,bottomMargin=14*mm)
    styles=getSampleStyleSheet()
    title_font="Times-Bold" if template=="Corporate Executive" else "Helvetica-Bold"
    body_font="Times-Roman" if template=="Corporate Executive" else "Helvetica"
    title_size=20 if template=="Corporate Executive" else 19 if template=="Minimalist ATS-Friendly" else 21
    styles.add(ParagraphStyle(name="CVName",parent=styles["Title"],fontName=title_font,fontSize=title_size,leading=title_size+4,textColor=accent_color,spaceAfter=3))
    styles.add(ParagraphStyle(name="CVHead",parent=styles["Heading2"],fontName="Helvetica-Bold",fontSize=10,leading=13,textColor=accent_color,spaceBefore=9,spaceAfter=3))
    styles.add(ParagraphStyle(name="CVBody",parent=styles["BodyText"],fontName=body_font,fontSize=8.2 if template=="Minimalist ATS-Friendly" else 8.7,leading=10.5 if template=="Minimalist ATS-Friendly" else 11.5,spaceAfter=3 if template=="Minimalist ATS-Friendly" else 4))
    story=[Paragraph(escape(str(profile.get("name") or "Your Name")),styles["CVName"])]
    contact=" | ".join(str(profile.get(k,"")) for k in ["headline","email","phone","location"] if profile.get(k))
    if contact: story.append(Paragraph(escape(contact),styles["CVBody"]))
    links=" | ".join(str(profile.get(k,"")) for k in ["linkedin","portfolio","github"] if profile.get(k))
    if links: story.append(Paragraph(escape(links),styles["CVBody"]))
    if photo:
        try:
            im=PILImage.open(BytesIO(photo)); im.thumbnail((240,240)); buf=BytesIO(); im.convert("RGB").save(buf,format="JPEG")
            story.append(Image(BytesIO(buf.getvalue()),width=22*mm,height=22*mm))
        except Exception: pass
    order=["summary","experience","education","skills","projects","certifications","languages","awards"]
    if template=="Academic / Fresh Graduate": order=["summary","education","projects","experience","skills","certifications","languages","awards"]
    for key in order:
        items=_items(profile,key)
        if not items: continue
        story.append(Paragraph(escape(SECTION_NAMES[key]),styles["CVHead"]))
        for item in items:
            story.append(Paragraph(escape(str(item)).replace("\n","<br/>"),styles["CVBody"]))
    doc.build(story)
    return out.getvalue()
