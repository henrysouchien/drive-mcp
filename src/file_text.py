"""Plain text out of file bytes, shared by the Google Drive and OneDrive readers."""

import io

from docx import Document as DocxDocument
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader


class UnsupportedFileType(ValueError):
    """A file whose text cannot be extracted here (images, archives, ...)."""

    def __init__(self, name: str, kind: str) -> None:
        self.name = name
        self.kind = kind
        super().__init__(f"Cannot read the text of '{name}' ({kind}).")


# Office formats by MIME type and by extension.
OFFICE_MIME_TYPES = {
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
}


def pdf_text(content: bytes) -> str:
    reader = PdfReader(io.BytesIO(content))
    return '\n'.join(text for page in reader.pages if (text := page.extract_text()))


def docx_text(content: bytes) -> str:
    doc = DocxDocument(io.BytesIO(content))
    return '\n\n'.join(p.text for p in doc.paragraphs if p.text.strip())


def xlsx_text(content: bytes) -> str:
    """Every sheet as CSV-like rows, each under a `=== Sheet: <name> ===` line."""
    buffer = io.BytesIO(content)
    try:
        wb = load_workbook(buffer, read_only=True, data_only=True)
    except Exception:
        buffer.seek(0)
        try:
            wb = load_workbook(buffer, data_only=True)
        except Exception:
            buffer.seek(0)
            wb = load_workbook(buffer)

    all_sheets = []
    for sheet_name in wb.sheetnames:
        rows = []
        for row in wb[sheet_name].iter_rows(values_only=True):
            row_str = ','.join(str(cell) if cell is not None else '' for cell in row)
            if row_str.strip(','):
                rows.append(row_str)
        if rows:
            all_sheets.append(f"=== Sheet: {sheet_name} ===\n" + '\n'.join(rows))

    wb.close()
    return '\n\n'.join(all_sheets) if all_sheets else "Spreadsheet is empty or could not be parsed."


def pptx_text(content: bytes) -> str:
    slides_text = []
    for i, slide in enumerate(Presentation(io.BytesIO(content)).slides, 1):
        parts = [f"=== Slide {i} ==="]
        parts.extend(shape.text for shape in slide.shapes if hasattr(shape, "text") and shape.text.strip())
        if len(parts) > 1:
            slides_text.append('\n'.join(parts))
    return '\n\n'.join(slides_text)


EXTRACTORS = {'pdf': pdf_text, 'docx': docx_text, 'xlsx': xlsx_text, 'pptx': pptx_text}
