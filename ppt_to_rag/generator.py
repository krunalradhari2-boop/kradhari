"""
DOCX generator.

Converts the structured Markdown produced by the analyzer into a styled
.docx document. The Markdown subset supported is exactly what the
analyzer's system prompts emit:

  # H1
  ## H2
  ### H3
  - bullet
  *italic*  **bold**
  blank lines = paragraph breaks
"""
from __future__ import annotations

import os
import re
from datetime import datetime
from typing import List

from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Pt, RGBColor

from analyzer import PresentationAnalysis


_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
_ITALIC_RE = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")


def _add_runs_with_inline(paragraph, text: str) -> None:
    """Add text to a paragraph, honoring **bold** and *italic*."""
    # Tokenize on bold first, then italic within each piece.
    pos = 0
    for m in _BOLD_RE.finditer(text):
        before = text[pos:m.start()]
        if before:
            _add_italic_aware(paragraph, before, bold=False)
        _add_italic_aware(paragraph, m.group(1), bold=True)
        pos = m.end()
    tail = text[pos:]
    if tail:
        _add_italic_aware(paragraph, tail, bold=False)


def _add_italic_aware(paragraph, text: str, bold: bool) -> None:
    pos = 0
    for m in _ITALIC_RE.finditer(text):
        before = text[pos:m.start()]
        if before:
            r = paragraph.add_run(before)
            r.bold = bold
        r = paragraph.add_run(m.group(1))
        r.bold = bold
        r.italic = True
        pos = m.end()
    tail = text[pos:]
    if tail:
        r = paragraph.add_run(tail)
        r.bold = bold


def _add_heading(doc: Document, text: str, level: int) -> None:
    h = doc.add_heading(level=min(level, 4))
    run = h.add_run(text)
    if level == 1:
        run.font.size = Pt(20)
        run.font.color.rgb = RGBColor(0x14, 0x2A, 0x5C)
    elif level == 2:
        run.font.size = Pt(15)
        run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x8C)
    else:
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)


def _render_markdown(doc: Document, md: str) -> None:
    """Render a Markdown string into the open Document."""
    if not md:
        return
    lines = md.splitlines()
    i = 0
    n = len(lines)
    while i < n:
        raw = lines[i]
        line = raw.rstrip()

        if not line.strip():
            i += 1
            continue

        # Headings
        if line.startswith("#"):
            m = re.match(r"^(#{1,6})\s+(.*)$", line)
            if m:
                level = len(m.group(1))
                _add_heading(doc, m.group(2).strip(), level)
                i += 1
                continue

        # Bulleted list (consecutive lines)
        if line.lstrip().startswith(("- ", "* ")):
            while i < n and lines[i].lstrip().startswith(("- ", "* ")):
                item_text = lines[i].lstrip()[2:].strip()
                p = doc.add_paragraph(style="List Bullet")
                _add_runs_with_inline(p, item_text)
                i += 1
            continue

        # Horizontal rule
        if line.strip() in ("---", "***", "___"):
            doc.add_paragraph().add_run().add_break()
            i += 1
            continue

        # Normal paragraph (collect contiguous non-empty, non-list lines)
        para_lines: List[str] = []
        while (
            i < n
            and lines[i].strip()
            and not lines[i].lstrip().startswith(("- ", "* ", "#"))
        ):
            para_lines.append(lines[i].rstrip())
            i += 1
        p = doc.add_paragraph()
        _add_runs_with_inline(p, " ".join(para_lines))


def _add_cover_page(doc: Document, source_name: str, slide_count: int,
                    model_label: str) -> None:
    title = doc.add_paragraph()
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    r = title.add_run("RAG-Optimized Knowledge Document")
    r.bold = True
    r.font.size = Pt(26)
    r.font.color.rgb = RGBColor(0x14, 0x2A, 0x5C)

    sub = doc.add_paragraph()
    sub.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    sr = sub.add_run(f"Source: {source_name}")
    sr.font.size = Pt(13)
    sr.italic = True

    meta = doc.add_paragraph()
    meta.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    mr = meta.add_run(
        f"Slides analyzed: {slide_count}    |    "
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}    |    "
        f"Model: {model_label}"
    )
    mr.font.size = Pt(10)
    mr.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.add_paragraph()
    doc.add_paragraph(
        "This document was automatically generated from a PowerPoint "
        "presentation. Each slide section is self-contained and optimized "
        "for retrieval-augmented generation (RAG) pipelines and vector "
        "search ingestion."
    )
    doc.add_page_break()


def build_docx(
    analysis: PresentationAnalysis,
    source_pptx_path: str,
    output_path: str,
    model_label: str = "openai/gpt-5.2",
) -> str:
    """Build the final .docx file. Returns the output path."""
    doc = Document()

    # Default body style
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    _add_cover_page(
        doc,
        source_name=os.path.basename(source_pptx_path),
        slide_count=len(analysis.slides),
        model_label=model_label,
    )

    # Presentation-level sections (executive summary, glossary, master summary)
    if analysis.master_markdown:
        _render_markdown(doc, analysis.master_markdown)
        doc.add_page_break()
    elif analysis.master_error:
        _add_heading(doc, "Presentation Summary", 1)
        doc.add_paragraph(
            f"Master summary could not be generated: {analysis.master_error}"
        )
        doc.add_page_break()

    # Per-slide sections
    _add_heading(doc, "Slide-by-Slide Analysis", 1)
    for s in analysis.slides:
        _render_markdown(doc, s.markdown)
        if s.error:
            warn = doc.add_paragraph()
            wr = warn.add_run(f"[Note: LLM error for this slide — {s.error}]")
            wr.italic = True
            wr.font.color.rgb = RGBColor(0xB0, 0x00, 0x00)
        doc.add_paragraph()  # spacer

    doc.save(output_path)
    return output_path
