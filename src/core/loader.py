"""Unified file loader: convert .doc / .pdf to temporary .docx for processing.

Supports three input formats:
  - .docx  →  loaded directly via python-docx
  - .doc   →  converted via win32com (requires Microsoft Word installed on Windows)
  - .pdf   →  converted via PyMuPDF (fitz)
"""

import os
import tempfile
from pathlib import Path
from typing import Optional

# ──────────────────────────────────────────────
# .doc → .docx  via win32com
# ──────────────────────────────────────────────

def _doc_to_docx(source: str, target: str) -> None:
    """Convert a legacy .doc file to .docx using Microsoft Word (win32com)."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(
            str(Path(source).resolve()),
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        doc.SaveAs(str(Path(target).resolve()), FileFormat=16)  # 16 = wdFormatXMLDocument
        doc.Close()
    finally:
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


# ──────────────────────────────────────────────
# .pdf → .docx  via PyMuPDF
# ──────────────────────────────────────────────

def _pdf_to_docx(source: str, target: str) -> None:
    """Extract text from PDF via PyMuPDF and write a .docx via python-docx."""
    import fitz  # PyMuPDF
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    pdf_doc = fitz.open(source)
    out = Document()

    # ── style setup ──
    style = out.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(10.5)
    style.paragraph_format.line_spacing = 1.5

    for page_num in range(len(pdf_doc)):
        page = pdf_doc[page_num]
        blocks = page.get_text("dict")["blocks"]

        for block in blocks:
            if block["type"] != 0:  # 0 = text block
                continue

            for line in block.get("lines", []):
                spans = line.get("spans", [])
                text = "".join(s["text"] for s in spans).strip()
                if not text:
                    continue

                # Detect heading-like text (bold + larger font)
                font_sizes = [s.get("size", 10.5) for s in spans]
                is_bold = any(s.get("bold", False) for s in spans)
                avg_size = sum(font_sizes) / len(font_sizes) if font_sizes else 10.5

                if is_bold and avg_size >= 14:
                    p = out.add_heading(text, level=1)
                elif is_bold and avg_size >= 12:
                    p = out.add_heading(text, level=2)
                elif is_bold and avg_size >= 11:
                    p = out.add_heading(text, level=3)
                else:
                    p = out.add_paragraph(text)

                # Preserve alignment hints
                if "dir" in block and block["dir"] == (0, -1):  # RTL
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Page separator (not visible, just for fallback page counting)
        if page_num < len(pdf_doc) - 1:
            out.add_page_break()

    out.save(target)
    pdf_doc.close()


# ──────────────────────────────────────────────
# Public API
# ──────────────────────────────────────────────

SUPPORTED_EXTENSIONS = {".docx", ".doc", ".pdf"}


def convert_to_docx(source: str) -> str:
    """Convert source file to .docx if needed.

    Returns the path to a .docx file.  If the source is already .docx,
    returns it unchanged.  Otherwise a temporary .docx is created and
    the caller **must** call clean_up() to remove it.
    """
    ext = Path(source).suffix.lower()

    if ext == ".docx":
        return source

    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError(f"Unsupported file type: {ext}.  Supported: {', '.join(sorted(SUPPORTED_EXTENSIONS))}")

    # Create a temporary .docx
    fd, tmp_path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)

    if ext == ".doc":
        _doc_to_docx(source, tmp_path)
    elif ext == ".pdf":
        _pdf_to_docx(source, tmp_path)

    return tmp_path


def get_temp_path(original_path: str) -> Optional[str]:
    """If *original_path* was converted (i.e. it's not .docx), return the
    temp path that was created.  Otherwise return None."""
    ext = Path(original_path).suffix.lower()
    return None if ext == ".docx" else original_path


def clean_up(paths: list[str]) -> None:
    """Remove temporary files that were created during conversion."""
    for p in paths:
        try:
            if p and Path(p).exists():
                Path(p).unlink(missing_ok=True)
        except Exception:
            pass
