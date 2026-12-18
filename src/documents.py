"""Professional PDF and DOCX CV exports with consistent visual hierarchy and optional headshot."""
from io import BytesIO
from xml.sax.saxutils import escape

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Image, Table, TableStyle, Spacer,
    KeepTogether, HRFlowable
)
from PIL import Image as PILImage

ACCENTS = {
    "Navy": "203864", "Blue": "3157D5", "Teal": "147D78",
    "Burgundy": "7A2945", "Black": "222222"
}
SECTION_NAMES = {
    "summary": "Professional Profile", "experience": "Experience",
    "education": "Education", "skills": "Core Skills",
    "projects": "Projects", "certifications": "Certifications",
    "languages": "Languages", "awards": "Awards & Activities"
}


def _list(profile, key):
    value = profile.get(key, [])
    if isinstance(value, list):
        return value
    return [value] if value else []


def _clean(value):
    return str(value or "").strip()


def _items(profile, key):
    if key == "summary":
        return [_clean(profile.get("summary"))] if profile.get("summary") else []
    if key == "skills":
        return [x for x in _list(profile, key) if _clean(x)]
    result = []
    for item in _list(profile, key):
        if isinstance(item, dict):
            title = item.get("title") or item.get("degree") or item.get("name") or item.get("company") or item.get("institution") or ""
            meta = [item.get("company") if title != item.get("company") else "",
                    item.get("institution"), item.get("dates"), item.get("grade"),
                    item.get("field"), item.get("issuer")]
            details = " | ".join(_clean(x) for x in meta if _clean(x))
            body = item.get("responsibilities") or item.get("achievements") or item.get("description") or item.get("tools") or ""
            link = item.get("link")
            result.append({"title": _clean(title), "meta": details, "body": _clean(body), "link": _clean(link)})
        elif _clean(item):
            result.append({"title": "", "meta": "", "body": _clean(item), "link": ""})
    return result


def _effective_color(template, accent):
    if template == "Minimalist ATS-Friendly":
        return ACCENTS["Black"]
    if template == "Corporate Executive":
        return ACCENTS["Navy"]
    return ACCENTS.get(accent, ACCENTS["Blue"])


def _docx_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def _docx_cell_margins(cell, top=120, start=150, bottom=120, end=150):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    margins = OxmlElement("w:tcMar")
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = OxmlElement("w:" + m)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")
        margins.append(node)
    tc_pr.append(margins)


def _docx_add_section(doc, key, color, compact=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8 if compact else 11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(SECTION_NAMES[key].upper())
    run.bold = True
    run.font.name = "Aptos"
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor.from_string(color)
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "10")
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    pPr.append(borders)


def build_docx(profile, template="Modern Professional", accent="Blue", photo=None):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(.55)
    sec.bottom_margin = Inches(.55)
    sec.left_margin = Inches(.68)
    sec.right_margin = Inches(.68)
    color = _effective_color(template, accent)
    font_name = {"Modern Professional": "Aptos", "Corporate Executive": "Georgia",
                 "Academic / Fresh Graduate": "Calibri", "Minimalist ATS-Friendly": "Arial"}.get(template, "Aptos")
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(9 if template != "Minimalist ATS-Friendly" else 8.5)
    normal.font.color.rgb = RGBColor(45, 52, 64)
    normal.paragraph_format.space_after = Pt(3)

    # Strong, clean header band with optional photo aligned to the right.
    header = doc.add_table(rows=1, cols=2 if photo else 1)
    header.alignment = WD_TABLE_ALIGNMENT.CENTER
    header.autofit = False
    header.columns[0].width = Inches(5.9 if photo else 6.7)
    if photo:
        header.columns[1].width = Inches(.9)
    left = header.cell(0, 0)
    left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    _docx_shading(left, color)
    _docx_cell_margins(left, 220, 250, 220, 180)
    p = left.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(_clean(profile.get("name")) or "Your Name")
    r.bold = True
    r.font.name = font_name
    r.font.size = Pt(23)
    r.font.color.rgb = RGBColor(255, 255, 255)
    headline = _clean(profile.get("headline"))
    if headline:
        p = left.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(headline)
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(235, 240, 250)
    contact = "  •  ".join(_clean(profile.get(k)) for k in ("email", "phone", "location") if _clean(profile.get(k)))
    links = "  •  ".join(_clean(profile.get(k)) for k in ("linkedin", "portfolio", "github") if _clean(profile.get(k)))
    for line in (contact, links):
        if line:
            p = left.add_paragraph()
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(line)
            r.font.size = Pt(7.5)
            r.font.color.rgb = RGBColor(245, 247, 252)
    if photo:
        right = header.cell(0, 1)
        right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        _docx_shading(right, color)
        _docx_cell_margins(right, 100, 60, 100, 100)
        try:
            right.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            right.paragraphs[0].add_run().add_picture(BytesIO(photo), width=Inches(.82), height=Inches(.95))
        except Exception:
            pass

    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    order = ["summary", "experience", "education", "skills", "projects", "certifications", "languages", "awards"]
    if template == "Academic / Fresh Graduate":
        order = ["summary", "education", "projects", "experience", "skills", "certifications", "languages", "awards"]
    for key in order:
        entries = _items(profile, key)
        if not entries:
            continue
        _docx_add_section(doc, key, color, template == "Minimalist ATS-Friendly")
        if key == "skills":
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            p.add_run("  •  ".join(_clean(x) for x in entries))
            continue
        for entry in entries:
            if isinstance(entry, str):
                p = doc.add_paragraph(entry)
                p.paragraph_format.space_after = Pt(5)
                continue
            if entry["title"]:
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.keep_with_next = bool(entry["meta"] or entry["body"])
                r = p.add_run(entry["title"])
                r.bold = True
                r.font.size = Pt(9.5)
            if entry["meta"]:
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(2)
                r = p.add_run(entry["meta"])
                r.italic = True
                r.font.size = Pt(8)
                r.font.color.rgb = RGBColor(100, 108, 120)
            if entry["body"]:
                for line in entry["body"].splitlines():
                    p = doc.add_paragraph(style="List Bullet")
                    p.paragraph_format.left_indent = Inches(.22)
                    p.paragraph_format.first_line_indent = Inches(-.12)
                    p.paragraph_format.space_after = Pt(2)
                    p.add_run(line)
            if entry["link"]:
                p = doc.add_paragraph(entry["link"])
                p.paragraph_format.space_after = Pt(3)
                for r in p.runs:
                    r.font.size = Pt(8)
                    r.font.color.rgb = RGBColor.from_string(color)

    # Subtle footer on every page.
    for section in doc.sections:
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = footer.add_run("Prepared with AI Career Studio  •  Please verify all information before applying")
        run.font.size = Pt(7)
        run.font.color.rgb = RGBColor(130, 136, 146)
    out = BytesIO()
    doc.save(out)
    return out.getvalue()


def _pdf_image(photo, max_w=25*mm, max_h=30*mm):
    if not photo:
        return None
    try:
        im = PILImage.open(BytesIO(photo)).convert("RGB")
        im.thumbnail((500, 600))
        buf = BytesIO()
        im.save(buf, format="JPEG", quality=88)
        buf.seek(0)
        return Image(buf, width=max_w, height=max_h, kind="proportional")
    except Exception:
        return None


def _pdf_footer(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#E4E8EF"))
    canvas.setLineWidth(.5)
    canvas.line(17*mm, 11*mm, A4[0]-17*mm, 11*mm)
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(colors.HexColor("#87909F"))
    canvas.drawString(17*mm, 7*mm, "AI Career Studio  •  Verify all information before applying")
    canvas.drawRightString(A4[0]-17*mm, 7*mm, f"Page {doc.page}")
    canvas.restoreState()


def build_pdf(profile, template="Modern Professional", accent="Blue", photo=None):
    color_hex = _effective_color(template, accent)
    accent_color = colors.HexColor("#" + color_hex)
    pale = colors.HexColor("#F1F4F9")
    out = BytesIO()
    doc = SimpleDocTemplate(out, pagesize=A4, rightMargin=17*mm, leftMargin=17*mm,
                            topMargin=15*mm, bottomMargin=17*mm)
    base = getSampleStyleSheet()
    styles = {
        "name": ParagraphStyle("StudioName", parent=base["Title"], fontName="Helvetica-Bold",
                               fontSize=21, leading=24, textColor=colors.white, spaceAfter=3),
        "headline": ParagraphStyle("StudioHeadline", parent=base["Normal"], fontSize=9.5,
                                   leading=12, textColor=colors.HexColor("#E9EFFB"), spaceAfter=4),
        "contact": ParagraphStyle("StudioContact", parent=base["Normal"], fontSize=7.3,
                                  leading=9.5, textColor=colors.white),
        "section": ParagraphStyle("StudioSection", parent=base["Heading2"], fontName="Helvetica-Bold",
                                  fontSize=9.5, leading=12, textColor=accent_color, spaceBefore=9,
                                  spaceAfter=4, keepWithNext=True),
        "entry": ParagraphStyle("StudioEntry", parent=base["BodyText"], fontName="Helvetica",
                                fontSize=8.5 if template != "Minimalist ATS-Friendly" else 8,
                                leading=11, textColor=colors.HexColor("#303846"), spaceAfter=3),
        "entry_title": ParagraphStyle("StudioEntryTitle", parent=base["BodyText"], fontName="Helvetica-Bold",
                                      fontSize=9, leading=11, textColor=colors.HexColor("#202A3A"),
                                      spaceBefore=3, spaceAfter=1, keepWithNext=True),
        "meta": ParagraphStyle("StudioMeta", parent=base["BodyText"], fontName="Helvetica-Oblique",
                               fontSize=7.5, leading=9, textColor=colors.HexColor("#788292"), spaceAfter=2),
        "skill": ParagraphStyle("StudioSkill", parent=base["BodyText"], fontSize=8.5,
                                leading=12, textColor=colors.HexColor("#303846"), spaceAfter=4),
    }
    story = []
    name = Paragraph(escape(_clean(profile.get("name")) or "Your Name"), styles["name"])
    header_parts = [name]
    if profile.get("headline"):
        header_parts.append(Paragraph(escape(_clean(profile["headline"])), styles["headline"]))
    contact = "  |  ".join(_clean(profile.get(k)) for k in ("email", "phone", "location") if _clean(profile.get(k)))
    links = "  |  ".join(_clean(profile.get(k)) for k in ("linkedin", "portfolio", "github") if _clean(profile.get(k)))
    if contact:
        header_parts.append(Paragraph(escape(contact), styles["contact"]))
    if links:
        header_parts.append(Paragraph(escape(links), styles["contact"]))
    photo_flowable = _pdf_image(photo)
    if photo_flowable:
        header_table = Table([[header_parts, photo_flowable]], colWidths=[doc.width-29*mm, 29*mm])
    else:
        header_table = Table([[header_parts]], colWidths=[doc.width])
    header_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), accent_color),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7*mm),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5*mm),
        ("TOPPADDING", (0, 0), (-1, -1), 5*mm),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5*mm),
    ]))
    story.extend([header_table, Spacer(1, 3*mm)])

    order = ["summary", "experience", "education", "skills", "projects", "certifications", "languages", "awards"]
    if template == "Academic / Fresh Graduate":
        order = ["summary", "education", "projects", "experience", "skills", "certifications", "languages", "awards"]
    for key in order:
        entries = _items(profile, key)
        if not entries:
            continue
        heading = Table([[Paragraph(escape(SECTION_NAMES[key].upper()), styles["section"])]], colWidths=[doc.width])
        heading.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), pale),
            ("LINEBEFORE", (0, 0), (0, -1), 2.5, accent_color),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ]))
        story.append(heading)
        story.append(Spacer(1, 1.5*mm))
        if key == "skills":
            story.append(Paragraph("  •  ".join(escape(_clean(x)) for x in entries), styles["skill"]))
            continue
        for entry in entries:
            if isinstance(entry, str):
                story.append(Paragraph(escape(entry).replace("\n", "<br/>"), styles["entry"]))
                continue
            block = []
            if entry["title"]:
                block.append(Paragraph(escape(entry["title"]), styles["entry_title"]))
            if entry["meta"]:
                block.append(Paragraph(escape(entry["meta"]), styles["meta"]))
            if entry["body"]:
                for line in entry["body"].splitlines():
                    block.append(Paragraph("•  " + escape(line), styles["entry"]))
            if entry["link"]:
                block.append(Paragraph(escape(entry["link"]), styles["meta"]))
            if block:
                story.append(KeepTogether(block))
    doc.build(story, onFirstPage=_pdf_footer, onLaterPages=_pdf_footer)
    return out.getvalue()
