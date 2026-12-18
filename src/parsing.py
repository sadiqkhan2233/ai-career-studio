from io import BytesIO
from docx import Document
from pypdf import PdfReader

MAX_FILE_BYTES = 10 * 1024 * 1024

def extract_text(uploaded_file):
    name = (uploaded_file.name or "").lower()
    data = uploaded_file.getvalue()
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("File is larger than the 10 MB limit.")
    if name.endswith(".pdf"):
        reader = PdfReader(BytesIO(data))
        text = "\n".join(page.extract_text() or "" for page in reader.pages)
        if not text.strip():
            raise ValueError("No selectable text was found. This may be a scanned PDF; use a text-based PDF or paste the CV text.")
        return text[:45000]
    if name.endswith(".docx"):
        doc = Document(BytesIO(data))
        chunks = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                chunks.append(" | ".join(c.text for c in row.cells))
        text = "\n".join(chunks)
        if not text.strip():
            raise ValueError("No readable text was found in this DOCX.")
        return text[:45000]
    if name.endswith(".txt"):
        return data.decode("utf-8-sig", errors="replace")[:45000]
    raise ValueError("Unsupported file. Upload PDF, DOCX or TXT.")
