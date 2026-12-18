from io import BytesIO
from docx import Document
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
