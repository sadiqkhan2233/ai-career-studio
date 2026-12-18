from io import BytesIO
from docx import Document
from reportlab.pdfgen import canvas
import pytest
from src.parsing import extract_text
from src.scoring import keyword_alignment, quality_checks
from src.documents import build_pdf, build_docx

class Upload:
    def __init__(self,name,data): self.name=name; self._data=data
    def getvalue(self): return self._data

def test_txt_extraction():
    assert "Finance" in extract_text(Upload("cv.txt",b"Finance graduate"))

def test_invalid_file():
    with pytest.raises(ValueError): extract_text(Upload("cv.exe",b"bad"))

def test_oversized_file():
    with pytest.raises(ValueError): extract_text(Upload("cv.txt",b"x"*(10*1024*1024+1)))

def test_docx_export():
    data=build_docx({"name":"Test User","skills":["Excel"]})
    doc=Document(BytesIO(data))
    assert "Test User" in [p.text for p in doc.paragraphs]

def test_pdf_export():
    data=build_pdf({"name":"Test User","summary":"Finance graduate"})
    assert data.startswith(b"%PDF")

def test_keyword_alignment():
    result=keyword_alignment({"skills":["Excel","Financial Analysis"]},"Excel and Financial Analysis required")
    assert "excel" in result["matched"]
    assert result["coverage"] > 0

def test_quality_checks():
    checks=quality_checks({"name":"A","email":"a@b.com"})
    assert checks[0][1] is True
    assert checks[1][1] is True

def test_docx_extraction():
    stream=BytesIO()
    doc=Document()
    doc.add_paragraph("Accounting and Finance")
    doc.save(stream)
    assert "Accounting and Finance" in extract_text(Upload("resume.docx",stream.getvalue()))

def test_pdf_extraction():
    stream=BytesIO()
    pdf=canvas.Canvas(stream)
    pdf.drawString(72,720,"Financial Analyst Resume")
    pdf.save()
    assert "Financial Analyst Resume" in extract_text(Upload("resume.pdf",stream.getvalue()))


from src.validation import validate_contact_details


def test_contact_validation_accepts_valid_optional_fields():
    assert validate_contact_details(
        "person@example.com", "+92 300 1234567",
        "https://linkedin.com/in/person", "person.dev", "github.com/person"
    ) == []


def test_contact_validation_rejects_invalid_email_phone_and_urls():
    errors = validate_contact_details("not-an-email", "123", "not a url", "", "://bad")
    assert len(errors) == 4


def test_contact_validation_allows_blank_optional_fields():
    assert validate_contact_details() == []


def test_ai_bullet_writer_uses_supplied_statement(monkeypatch):
    from src import ai
    captured = {}
    def fake_ask(prompt, system=""):
        captured["prompt"] = prompt
        return "Improved bullet"
    monkeypatch.setattr(ai, "ask", fake_ask)
    result = ai.improve_bullet({"skills": ["Excel"]}, "Prepared reports", "Analyst")
    assert result == "Improved bullet"
    assert "Prepared reports" in captured["prompt"]
    assert "do not invent metrics" in captured["prompt"]


def test_cover_letter_prompt_uses_profile_and_job_ad(monkeypatch):
    from src import ai
    captured = {}
    def fake_ask(prompt, system=""):
        captured["prompt"] = prompt
        return "Draft letter"
    monkeypatch.setattr(ai, "ask", fake_ask)
    result = ai.generate_cover_letter({"name": "Test Candidate"}, "Finance analyst role", "Analyst", "Example Co")
    assert result == "Draft letter"
    assert "Test Candidate" in captured["prompt"]
    assert "Finance analyst role" in captured["prompt"]
    assert "[add detail]" in captured["prompt"]
