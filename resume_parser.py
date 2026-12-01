from typing import Any

from docx import Document
from PyPDF2 import PdfReader


def extract_text_from_resume(uploaded_file: Any) -> str:
    """Extract text from TXT, PDF, or DOCX resume uploads."""
    name = uploaded_file.name.lower()

    if name.endswith('.txt'):
        return uploaded_file.read().decode('utf-8', errors='ignore')

    if name.endswith('.pdf'):
        reader = PdfReader(uploaded_file)
        pages = [page.extract_text() or '' for page in reader.pages]
        return '\n'.join(pages)

    if name.endswith('.docx'):
        doc = Document(uploaded_file)
        return '\n'.join(paragraph.text for paragraph in doc.paragraphs if paragraph.text)

    raise ValueError('Unsupported file type. Please upload a .txt, .pdf, or .docx resume.')
