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
    SimpleDocTemplate, BaseDocTemplate, PageTemplate, Frame, FrameBreak, Paragraph, Image, Table, TableStyle, Spacer,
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


def _docx_run(paragraph, text, size=9, bold=False, color="303846", italic=False, font="Aptos"):
    run = paragraph.add_run(str(text or ""))
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor.from_string(color)
    return run


def _docx_section_block(container, key, color, font="Aptos", compact=False):
    p = container.add_paragraph()
    p.paragraph_format.space_before = Pt(7 if compact else 11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    _docx_run(p, SECTION_NAMES[key].upper(), 8.5, True, color, font=font)
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    pPr.append(borders)


def _docx_add_entries(container, key, entries, color, font="Aptos", compact=False):
    if not entries:
        return
    _docx_section_block(container, key, color, font, compact)
    if key == "skills":
        for item in entries:
            p = container.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            _docx_run(p, "•  " + _clean(item), 8.5, color="303846", font=font)
        return
    for entry in entries:
        if isinstance(entry, str):
            p = container.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            _docx_run(p, entry, 8.5, font=font)
            continue
        if entry["title"]:
            p = container.add_paragraph()
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.keep_with_next = bool(entry["meta"] or entry["body"])
            _docx_run(p, entry["title"], 9, True, "202A36", font=font)
        if entry["meta"]:
            p = container.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            _docx_run(p, entry["meta"], 7.5, False, "788292", True, font)
        if entry["body"]:
            for line in entry["body"].splitlines():
                p = container.add_paragraph()
                p.paragraph_format.left_indent = Inches(.16)
                p.paragraph_format.first_line_indent = Inches(-.12)
                p.paragraph_format.space_after = Pt(1.5)
                _docx_run(p, "•  " + line, 8.2, color="394354", font=font)
        if entry["link"]:
            p = container.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            _docx_run(p, entry["link"], 7.5, False, color, font=font)


def _docx_add_photo(cell, photo):
    if not photo:
        return
    try:
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.paragraphs[0].add_run().add_picture(BytesIO(photo), width=Inches(1.0), height=Inches(1.15))
    except Exception:
        pass


def build_docx(profile, template="Modern Professional", accent="Blue", photo=None):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(.48 if template == "Modern Professional" else .62)
    sec.bottom_margin = Inches(.55)
    sec.left_margin = Inches(.58)
    sec.right_margin = Inches(.58)
    color = _effective_color(template, accent)
    font = {"Modern Professional":"Aptos", "Corporate Executive":"Georgia",
            "Academic / Fresh Graduate":"Calibri", "Minimalist ATS-Friendly":"Arial"}.get(template, "Aptos")
    normal = doc.styles["Normal"]
    normal.font.name = font
    normal.font.size = Pt(8.5 if template != "Minimalist ATS-Friendly" else 9)
    normal.font.color.rgb = RGBColor(48, 56, 70)
    normal.paragraph_format.space_after = Pt(2)

    # ATS is deliberately single-column. Other templates use distinct visual structures.
    if template == "Modern Professional":
        # Reference-inspired two-column CV: dark information sidebar and
        # spacious white content column with a strong coloured name banner.
        layout = doc.add_table(rows=1, cols=2)
        layout.autofit = False
        layout.columns[0].width = Inches(2.15)
        layout.columns[1].width = Inches(4.85)
        side, main = layout.rows[0].cells
        _docx_shading(side, "263746")
        _docx_cell_margins(side, 220, 190, 220, 190)
        _docx_cell_margins(main, 180, 250, 160, 100)
        side.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        main.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

        def side_heading(label):
            p = side.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(5)
            _docx_run(p, label.upper(), 9, True, "FFFFFF")
            pPr = p._p.get_or_add_pPr()
            borders = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "8")
            bottom.set(qn("w:color"), "AFC1D0")
            borders.append(bottom)
            pPr.append(borders)

        def side_line(label, value):
            if not _clean(value):
                return
            p = side.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            _docx_run(p, label + ": ", 7.5, True, "FFFFFF")
            _docx_run(p, value, 7.5, False, "E6EDF3")

        # Contact and named profile links are deliberately labelled.
        side_heading("Contact")
        for label, key in [("Email","email"),("Phone","phone"),("Location","location")]:
            side_line(label, profile.get(key))
        profiles = [(label, key) for label, key in [
            ("LinkedIn","linkedin"),("Portfolio","portfolio"),("GitHub","github")
        ] if _clean(profile.get(key))]
        if profiles:
            side_heading("Online Profiles")
            for label, key in profiles:
                side_line(label, profile.get(key))
        for key, heading in [("skills","Core Skills"),("certifications","Certifications"),
                             ("languages","Languages"),("awards","Honours & Awards"),
                             ("interests","Interests")]:
            vals = _items(profile, key)
            if vals:
                side_heading(heading)
                for entry in vals:
                    value = entry if isinstance(entry, str) else (entry["title"] or entry["body"])
                    if value:
                        p = side.add_paragraph()
                        p.paragraph_format.space_after = Pt(3)
                        _docx_run(p, "•  " + _clean(value), 7.8, False, "E6EDF3")

        banner = main.add_table(rows=1, cols=2 if photo else 1)
        banner.autofit = False
        banner.columns[0].width = Inches(3.75 if photo else 4.55)
        if photo:
            banner.columns[1].width = Inches(.85)
        name_cell = banner.cell(0,0)
        _docx_shading(name_cell, color)
        _docx_cell_margins(name_cell, 250, 220, 250, 150)
        p = name_cell.paragraphs[0]
        _docx_run(p, _clean(profile.get("name")) or "YOUR NAME", 22, True, "FFFFFF", font="Aptos Display")
        p = name_cell.add_paragraph()
        _docx_run(p, _clean(profile.get("headline")), 9.5, True, "E7EDFA")
        if photo:
            photo_cell = banner.cell(0,1)
            _docx_shading(photo_cell, color)
            _docx_cell_margins(photo_cell, 80, 60, 80, 60)
            _docx_add_photo(photo_cell, photo)

        def main_heading(label):
            p = main.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            _docx_run(p, label.upper(), 9.5, True, "263746")
            pPr = p._p.get_or_add_pPr()
            borders = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "8")
            bottom.set(qn("w:color"), color)
            borders.append(bottom)
            pPr.append(borders)

        for key in ["summary", "education", "experience", "projects"]:
            entries = _items(profile, key)
            if entries:
                main_heading(SECTION_NAMES[key])
                # Render content without duplicating the section heading.
                if key == "summary":
                    for entry in entries:
                        p = main.add_paragraph()
                        _docx_run(p, entry, 8.5, False, "394354")
                else:
                    for entry in entries:
                        if isinstance(entry, str):
                            p = main.add_paragraph()
                            _docx_run(p, entry, 8.2, False, "394354")
                            continue
                        if entry["title"]:
                            p = main.add_paragraph()
                            p.paragraph_format.space_before = Pt(3)
                            p.paragraph_format.space_after = Pt(1)
                            _docx_run(p, entry["title"], 9, True, "202A36")
                        if entry["meta"]:
                            p = main.add_paragraph()
                            p.paragraph_format.space_after = Pt(2)
                            _docx_run(p, entry["meta"], 7.5, False, "788292", True)
                        if entry["body"]:
                            p = main.add_paragraph()
                            p.paragraph_format.space_after = Pt(2)
                            _docx_run(p, "•  " + entry["body"], 8.1, False, "394354")
                        if entry["link"]:
                            p = main.add_paragraph()
                            _docx_run(p, "GitHub / Project link: " + entry["link"], 7.4, False, color)
    else:
        # Executive uses a restrained serif hierarchy; Academic prioritizes credentials;
        # ATS uses a plain one-column structure with no shaded tables or photo.
        if template == "Corporate Executive":
            p=doc.add_paragraph()
            p.paragraph_format.space_after=Pt(2)
            _docx_run(p,_clean(profile.get("name")) or "YOUR NAME",25,True,"172B4D",font="Georgia")
            p=doc.add_paragraph()
            p.paragraph_format.space_after=Pt(5)
            _docx_run(p,_clean(profile.get("headline")),10,False,color,font="Georgia")
            pPr=p._p.get_or_add_pPr()
            borders=OxmlElement("w:pBdr"); bottom=OxmlElement("w:bottom")
            bottom.set(qn("w:val"),"single"); bottom.set(qn("w:sz"),"18")
            bottom.set(qn("w:color"),color); borders.append(bottom); pPr.append(borders)
        else:
            p=doc.add_paragraph()
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            _docx_run(p,_clean(profile.get("name")) or "YOUR NAME",21,True,"202A36",font=font)
            p=doc.add_paragraph()
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            _docx_run(p,_clean(profile.get("headline")),9.5,True,color,font=font)
        contact="  •  ".join(_clean(profile.get(k)) for k in ("email","phone","location","linkedin","portfolio","github") if _clean(profile.get(k)))
        if contact:
            p=doc.add_paragraph()
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            _docx_run(p,contact,7.5,False,"687386",font=font)
        if photo and template != "Minimalist ATS-Friendly":
            p=doc.add_paragraph()
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            try: p.add_run().add_picture(BytesIO(photo),width=Inches(.85),height=Inches(1.0))
            except Exception: pass
        order=["summary","experience","education","skills","projects","certifications","languages","awards"]
        if template=="Academic / Fresh Graduate":
            order=["summary","education","projects","experience","skills","certifications","awards","languages"]
        for key in order:
            _docx_add_entries(doc,key,_items(profile,key),color,font,template=="Minimalist ATS-Friendly")

    for section in doc.sections:
        footer=section.footer.paragraphs[0]
        footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
        _docx_run(footer,"AI Career Studio  •  Verify all details before applying",7,False,"9299A5")
    out=BytesIO()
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


def _pdf_styles(template, accent_color):
    base=getSampleStyleSheet()
    serif=template=="Corporate Executive"
    font="Times-Roman" if serif else "Helvetica"
    bold="Times-Bold" if serif else "Helvetica-Bold"
    return {
        "name":ParagraphStyle("StudioName2",parent=base["Title"],fontName=bold,fontSize=23,leading=26,textColor=colors.white,spaceAfter=3),
        "headline":ParagraphStyle("StudioHeadline2",parent=base["Normal"],fontName=font,fontSize=9.5,leading=12,textColor=colors.HexColor("#E8EEF8"),spaceAfter=4),
        "contact":ParagraphStyle("StudioContact2",parent=base["Normal"],fontSize=7.1,leading=9,textColor=colors.white),
        "section":ParagraphStyle("StudioSection2",parent=base["Heading2"],fontName=bold,fontSize=9,leading=11,textColor=accent_color,spaceBefore=7,spaceAfter=4,keepWithNext=True),
        "title":ParagraphStyle("StudioEntryTitle2",parent=base["BodyText"],fontName=bold,fontSize=8.7,leading=10.5,textColor=colors.HexColor("#202A36"),spaceBefore=3,spaceAfter=1,keepWithNext=True),
        "meta":ParagraphStyle("StudioMeta2",parent=base["BodyText"],fontName="Helvetica-Oblique",fontSize=7.2,leading=8.7,textColor=colors.HexColor("#788292"),spaceAfter=2),
        "body":ParagraphStyle("StudioBody2",parent=base["BodyText"],fontName=font,fontSize=8.1,leading=10.2,textColor=colors.HexColor("#394354"),spaceAfter=2),
        "small":ParagraphStyle("StudioSmall2",parent=base["BodyText"],fontName=font,fontSize=7.8,leading=9.8,textColor=colors.HexColor("#394354"),spaceAfter=2),
    }


def _pdf_section(key, entries, styles, color, width, sidebar=False):
    if not entries:
        return []
    heading=Paragraph(escape(SECTION_NAMES[key].upper()),styles["section"])
    rule=Table([[heading]],colWidths=[width])
    rule.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),colors.HexColor("#E9EEF5") if sidebar else colors.HexColor("#F2F4F8")),
        ("LINEBEFORE",(0,0),(0,-1),2,color),
        ("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),3),
        ("TOPPADDING",(0,0),(-1,-1),3),("BOTTOMPADDING",(0,0),(-1,-1),1),
    ]))
    out=[rule,Spacer(1,2*mm)]
    if key=="skills":
        for item in entries:
            out.append(Paragraph("•  "+escape(_clean(item)),styles["small"]))
        return out
    for entry in entries:
        if isinstance(entry,str):
            out.append(Paragraph(escape(entry).replace("\n","<br/>"),styles["body"]))
            continue
        block=[]
        if entry["title"]:
            block.append(Paragraph(escape(entry["title"]),styles["title"]))
        if entry["meta"]:
            block.append(Paragraph(escape(entry["meta"]),styles["meta"]))
        if entry["body"]:
            for line in entry["body"].splitlines():
                block.append(Paragraph("•  "+escape(line),styles["body"]))
        if entry["link"]:
            block.append(Paragraph(escape(entry["link"]),styles["meta"]))
        if block:
            out.append(KeepTogether(block))
            out.append(Spacer(1,1*mm))
    return out


def build_pdf(profile, template="Modern Professional", accent="Blue", photo=None):
    color_hex=_effective_color(template,accent)
    accent_color=colors.HexColor("#"+color_hex)
    out=BytesIO()
    doc=SimpleDocTemplate(out,pagesize=A4,rightMargin=15*mm,leftMargin=15*mm,topMargin=13*mm,bottomMargin=17*mm)
    styles=_pdf_styles(template,accent_color)
    name=escape(_clean(profile.get("name")) or "YOUR NAME")
    headline=escape(_clean(profile.get("headline")))
    contact="  |  ".join(_clean(profile.get(k)) for k in ("email","phone","location") if _clean(profile.get(k)))
    links="  |  ".join(_clean(profile.get(k)) for k in ("linkedin","portfolio","github") if _clean(profile.get(k)))
    photo_flow=_pdf_image(photo,24*mm,29*mm)

    if template=="Modern Professional":
        # Two independent frames let the sidebar and main content flow across
        # pages without forcing the entire CV into one unbreakable table.
        page_w, page_h = A4
        side_w = 67*mm
        header_h = 38*mm
        left_frame = Frame(0, 12*mm, side_w, page_h-12*mm-header_h,
                           leftPadding=8*mm, rightPadding=6*mm,
                           topPadding=4*mm, bottomPadding=5*mm, id="sidebar")
        main_frame = Frame(side_w, 12*mm, page_w-side_w-12*mm,
                           page_h-12*mm-header_h,
                           leftPadding=7*mm, rightPadding=7*mm,
                           topPadding=4*mm, bottomPadding=5*mm, id="main")

        def draw_reference_page(canvas, page_doc):
            canvas.saveState()
            canvas.setFillColor(colors.HexColor("#263746"))
            canvas.rect(0, 0, side_w, page_h, stroke=0, fill=1)
            canvas.setFillColor(accent_color)
            canvas.rect(side_w, page_h-header_h, page_w-side_w, header_h, stroke=0, fill=1)
            canvas.setFillColor(colors.white)
            canvas.setFont("Helvetica-Bold", 20)
            canvas.drawString(side_w+8*mm, page_h-17*mm, _clean(profile.get("name"))[:34] or "YOUR NAME")
            canvas.setFont("Helvetica", 9)
            canvas.drawString(side_w+8*mm, page_h-25*mm, _clean(profile.get("headline"))[:55])
            if photo:
                try:
                    from reportlab.lib.utils import ImageReader
                    import io
                    im = PILImage.open(io.BytesIO(photo)).convert("RGB")
                    im = im.resize((240, 240))
                    cx = page_w-22.5*mm
                    cy = page_h-21.5*mm
                    canvas.saveState()
                    circle = canvas.beginPath()
                    circle.circle(cx, cy, 13.5*mm)
                    canvas.clipPath(circle, stroke=0, fill=0)
                    canvas.drawImage(ImageReader(im), cx-13.5*mm, cy-13.5*mm,
                                     width=27*mm, height=27*mm, preserveAspectRatio=True, mask="auto")
                    canvas.restoreState()
                    canvas.setStrokeColor(colors.white)
                    canvas.setLineWidth(2)
                    canvas.circle(cx, cy, 13.5*mm, stroke=1, fill=0)
                except Exception:
                    pass
            canvas.setStrokeColor(colors.HexColor("#DCE3EA"))
            canvas.setLineWidth(.5)
            canvas.line(8*mm, 9*mm, page_w-8*mm, 9*mm)
            canvas.setFont("Helvetica", 6.5)
            canvas.setFillColor(colors.HexColor("#AAB6C2"))
            canvas.drawString(8*mm, 5*mm, "AI Career Studio · Verify all details before applying")
            canvas.drawRightString(page_w-8*mm, 5*mm, f"Page {page_doc.page}")
            canvas.restoreState()

        custom_doc = BaseDocTemplate(out, pagesize=A4, leftMargin=0, rightMargin=0,
                                     topMargin=0, bottomMargin=0)
        custom_doc.addPageTemplates([PageTemplate(id="ReferenceCV",
                                  frames=[left_frame, main_frame], onPage=draw_reference_page)])
        story = []
        # Sidebar starts with contact and clearly named web profiles.
        side_style = ParagraphStyle("SideText", parent=styles["small"],
                                    textColor=colors.HexColor("#E6EDF3"), fontSize=7.4,
                                    leading=9.5, spaceAfter=3)
        side_head = ParagraphStyle("SideHead", parent=styles["section"],
                                   textColor=colors.white, fontSize=9, leading=11,
                                   spaceBefore=8, spaceAfter=4)
        def side_heading(label):
            story.append(Paragraph(escape(label.upper()), side_head))
            story.append(HRFlowable(width="100%", thickness=.7,
                                    color=colors.HexColor("#AFC1D0"), spaceAfter=3))
        def side_value(label, value):
            if _clean(value):
                story.append(Paragraph("<b>"+escape(label)+":</b> "+escape(_clean(value)), side_style))
        side_heading("Contact")
        side_value("Email", profile.get("email"))
        side_value("Phone", profile.get("phone"))
        side_value("Location", profile.get("location"))
        online = [(label, profile.get(key)) for label,key in [
            ("LinkedIn","linkedin"),("Portfolio","portfolio"),("GitHub","github")
        ] if _clean(profile.get(key))]
        if online:
            side_heading("Online Profiles")
            for label, value in online:
                side_value(label, value)
        for key, label in [("skills","Core Skills"),("certifications","Certifications"),
                           ("languages","Languages"),("awards","Honours & Awards"),
                           ("interests","Interests")]:
            entries = _items(profile,key)
            if entries:
                side_heading(label)
                for entry in entries:
                    value = entry if isinstance(entry,str) else (entry["title"] or entry["body"])
                    if value:
                        story.append(Paragraph("•  "+escape(_clean(value)), side_style))
        story.append(FrameBreak())
        # Main column: accounting/finance education is prominent and its major
        # is printed as a distinct field in the education metadata.
        main_order = ["summary","education","experience","projects"]
        for key in main_order:
            entries = _items(profile,key)
            if entries:
                story.extend(_pdf_section(key,entries,styles,accent_color,
                                           page_w-side_w-14*mm,False))
        custom_doc.build(story)
        return out.getvalue()
    else:
        if template=="Corporate Executive":
            name_style=ParagraphStyle("ExecutiveName",parent=styles["name"],textColor=colors.HexColor("#172B4D"),fontName="Times-Bold",fontSize=25,leading=28)
            top=[Paragraph(name,name_style)]
            if headline: top.append(Paragraph(headline,ParagraphStyle("ExecutiveHeadline",parent=styles["headline"],textColor=accent_color,fontName="Times-Italic")))
            top.append(HRFlowable(width="100%",thickness=2.2,color=accent_color,spaceBefore=2,spaceAfter=5))
        else:
            centered=ParagraphStyle("CenteredName",parent=styles["name"],textColor=colors.HexColor("#202A36"),alignment=1,fontSize=20)
            top=[Paragraph(name,centered)]
            if headline:
                top.append(Paragraph(headline,ParagraphStyle("AcademicHeadline",parent=styles["headline"],textColor=accent_color,alignment=1)))
        contact_line="  •  ".join(_clean(profile.get(k)) for k in ("email","phone","location","linkedin","portfolio","github") if _clean(profile.get(k)))
        if contact_line:
            top.append(Paragraph(escape(contact_line),ParagraphStyle("ContactLine",parent=styles["meta"],alignment=1)))
        if photo_flow and template!="Minimalist ATS-Friendly":
            photo_table=Table([[photo_flow]],colWidths=[doc.width])
            photo_table.setStyle(TableStyle([("ALIGN",(0,0),(-1,-1),"CENTER"),("TOPPADDING",(0,0),(-1,-1),2),("BOTTOMPADDING",(0,0),(-1,-1),3)]))
            top.append(photo_table)
        story=top+[Spacer(1,2*mm)]
        order=["summary","experience","education","skills","projects","certifications","languages","awards"]
        if template=="Academic / Fresh Graduate":
            order=["summary","education","projects","experience","skills","certifications","awards","languages"]
        for key in order:
            story.extend(_pdf_section(key,_items(profile,key),styles,accent_color,doc.width,False))
    doc.build(story,onFirstPage=_pdf_footer,onLaterPages=_pdf_footer)
    return out.getvalue()
