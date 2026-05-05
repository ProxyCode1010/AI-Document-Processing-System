# pdf_utils.py — Extract text from uploaded PDF files
import io
import pdfplumber
from pypdf import PdfReader


def extract_text_from_pdf(file_bytes: bytes) -> str:
    """
    Try pdfplumber first (better layout handling), fall back to pypdf.
    Returns extracted text as a single string, or raises ValueError if empty.
    """
    text = _extract_pdfplumber(file_bytes)
    if not text.strip():
        text = _extract_pypdf(file_bytes)
    if not text.strip():
        raise ValueError(
            "Could not extract text from this PDF. "
            "It may be a scanned image-only PDF with no selectable text."
        )
    return text


def _extract_pdfplumber(file_bytes: bytes) -> str:
    pages = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                pages.append(page_text)
    return "\n\n".join(pages)


def _extract_pypdf(file_bytes: bytes) -> str:
    reader = PdfReader(io.BytesIO(file_bytes))
    pages = []
    for page in reader.pages:
        t = page.extract_text()
        if t:
            pages.append(t)
    return "\n\n".join(pages)


def pdf_page_count(file_bytes: bytes) -> int:
    reader = PdfReader(io.BytesIO(file_bytes))
    return len(reader.pages)