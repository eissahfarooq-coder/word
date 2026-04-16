"""
word_editor.py – Simple utilities for reading and editing .docx files.

Usage examples are shown in the README.  Run this file directly to see a
quick demonstration:

    python word_editor.py
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Optional

from docx import Document
from docx.shared import Pt, RGBColor


# ---------------------------------------------------------------------------
# Core helpers
# ---------------------------------------------------------------------------

def open_document(path: str | Path) -> Document:
    """Open an existing Word document and return it."""
    return Document(str(path))


def save_document(doc: Document, path: str | Path) -> None:
    """Save a Document object to *path*."""
    doc.save(str(path))


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------

def get_text(doc: Document) -> str:
    """Return all paragraph text joined by newlines."""
    return "\n".join(p.text for p in doc.paragraphs)


def list_paragraphs(doc: Document) -> list[str]:
    """Return a list of paragraph strings (including blank ones)."""
    return [p.text for p in doc.paragraphs]


# ---------------------------------------------------------------------------
# Editing
# ---------------------------------------------------------------------------

def replace_text(doc: Document, old: str, new: str, *, regex: bool = False) -> int:
    """Replace every occurrence of *old* with *new* across all paragraphs.

    When *regex* is True, *old* is treated as a regular-expression pattern and
    must be a valid Python regex; an invalid pattern raises ``re.error``.
    Returns the number of replacements made.

    Note: This preserves paragraph-level formatting but does not attempt to
    preserve mid-run character formatting for matches that span multiple runs.
    """
    count = 0
    pattern = re.compile(old) if regex else None

    for para in doc.paragraphs:
        if pattern:
            matches = pattern.findall(para.text)
            if matches:
                # Rebuild the full paragraph text, then clear runs and replace
                new_text = pattern.sub(new, para.text)
                _set_paragraph_text(para, new_text)
                count += len(matches)
        else:
            if old in para.text:
                count += para.text.count(old)
                new_text = para.text.replace(old, new)
                _set_paragraph_text(para, new_text)

    return count


def _set_paragraph_text(para, text: str) -> None:
    """Replace the text of *para* while keeping the first run's formatting."""
    if para.runs:
        para.runs[0].text = text
        for run in para.runs[1:]:
            run.text = ""
    else:
        para.add_run(text)


def add_paragraph(
    doc: Document,
    text: str,
    *,
    style: Optional[str] = None,
    bold: bool = False,
    italic: bool = False,
    font_size: Optional[int] = None,
    font_color: Optional[tuple[int, int, int]] = None,
) -> None:
    """Append a new paragraph to the document.

    Parameters
    ----------
    text:
        The paragraph content.
    style:
        A Word paragraph style name, e.g. ``"Heading 1"`` or ``"Normal"``.
    bold / italic:
        Apply bold or italic to the entire paragraph.
    font_size:
        Font size in points.
    font_color:
        RGB tuple, e.g. ``(255, 0, 0)`` for red.
    """
    para = doc.add_paragraph(text, style=style)
    if bold or italic or font_size or font_color:
        for run in para.runs:
            if bold:
                run.bold = True
            if italic:
                run.italic = True
            if font_size:
                run.font.size = Pt(font_size)
            if font_color:
                run.font.color.rgb = RGBColor(*font_color)


def set_paragraph_text_at(doc: Document, index: int, text: str) -> None:
    """Overwrite the text of the paragraph at *index* (0-based)."""
    para = doc.paragraphs[index]
    _set_paragraph_text(para, text)


def delete_paragraph_at(doc: Document, index: int) -> None:
    """Remove the paragraph at *index* from the document.

    Note: This relies on the internal ``_element`` attribute of python-docx's
    ``Paragraph`` class to manipulate the underlying XML tree directly.  This
    is the standard community-accepted approach for paragraph deletion; however,
    it depends on python-docx internals that could change in a future release.
    """
    para = doc.paragraphs[index]
    p = para._element
    p.getparent().remove(p)


# ---------------------------------------------------------------------------
# Quick demo / CLI
# ---------------------------------------------------------------------------

def _demo() -> None:
    """Create a sample document, edit it, and print the result."""
    import tempfile, os

    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        tmp_path = tmp.name

    try:
        # --- create a fresh document ---
        doc = Document()
        doc.add_paragraph("Hello, World!")
        doc.add_paragraph("This is a sample Word document.")
        doc.add_paragraph("Python makes editing .docx files easy.")
        save_document(doc, tmp_path)
        print(f"Created: {tmp_path}")

        # --- open and read ---
        doc = open_document(tmp_path)
        print("\n=== Original text ===")
        print(get_text(doc))

        # --- replace text ---
        n = replace_text(doc, "World", "Python")
        print(f"\nReplaced 'World' → 'Python' ({n} replacement(s))")

        # --- add a paragraph ---
        add_paragraph(doc, "Added via word_editor.py", bold=True, font_size=14)

        # --- save back ---
        save_document(doc, tmp_path)

        # --- verify ---
        doc2 = open_document(tmp_path)
        print("\n=== Edited text ===")
        print(get_text(doc2))

    finally:
        os.unlink(tmp_path)


if __name__ == "__main__":
    _demo()
