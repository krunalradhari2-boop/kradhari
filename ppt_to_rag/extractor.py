"""
PPT slide content extractor.
Extracts text, tables, charts info, speaker notes, and images from a .pptx file.
"""
from __future__ import annotations

import base64
import io
from dataclasses import dataclass, field
from typing import List, Optional

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


@dataclass
class SlideImage:
    """A single image extracted from a slide."""
    index: int                # order on the slide
    mime_type: str            # image/png or image/jpeg
    base64_data: str          # base64-encoded image data (re-encoded as PNG/JPEG)
    width: int
    height: int


@dataclass
class SlideTable:
    """A table extracted from a slide."""
    rows: List[List[str]] = field(default_factory=list)

    def to_markdown(self) -> str:
        if not self.rows:
            return ""
        lines = []
        header = self.rows[0]
        lines.append("| " + " | ".join(c or "" for c in header) + " |")
        lines.append("|" + "|".join(["---"] * len(header)) + "|")
        for row in self.rows[1:]:
            lines.append("| " + " | ".join(c or "" for c in row) + " |")
        return "\n".join(lines)


@dataclass
class SlideContent:
    number: int
    title: str
    text: str
    tables: List[SlideTable] = field(default_factory=list)
    charts: List[str] = field(default_factory=list)   # textual descriptions of chart shapes
    notes: str = ""
    images: List[SlideImage] = field(default_factory=list)

    def text_payload(self) -> str:
        """Plain text representation of structured content (no images)."""
        parts = [f"SLIDE TITLE: {self.title or '(untitled)'}", "", "EXTRACTED TEXT:", self.text or "(no text)"]
        if self.tables:
            parts.append("")
            parts.append("TABLES:")
            for i, t in enumerate(self.tables, 1):
                parts.append(f"-- Table {i} --")
                parts.append(t.to_markdown())
        if self.charts:
            parts.append("")
            parts.append("CHARTS:")
            for c in self.charts:
                parts.append(f"- {c}")
        if self.notes:
            parts.append("")
            parts.append("SPEAKER NOTES:")
            parts.append(self.notes)
        return "\n".join(parts)


# --------------------------------------------------------------------------- #
# Internal helpers
# --------------------------------------------------------------------------- #

_MAX_IMAGE_SIDE = 1600  # px — keep payloads reasonable for vision models


def _normalize_image(blob: bytes) -> Optional[SlideImage]:
    """Decode bytes into a Pillow image, transcode to PNG/JPEG, and base64-encode."""
    try:
        img = Image.open(io.BytesIO(blob))
        img.load()
    except Exception:
        return None

    # Animated images -> take first frame
    if getattr(img, "is_animated", False):
        img.seek(0)

    # Normalize mode
    if img.mode in ("P", "LA"):
        img = img.convert("RGBA")
    if img.mode == "CMYK":
        img = img.convert("RGB")

    # Resize if huge
    if max(img.size) > _MAX_IMAGE_SIDE:
        ratio = _MAX_IMAGE_SIDE / float(max(img.size))
        new_size = (int(img.size[0] * ratio), int(img.size[1] * ratio))
        img = img.resize(new_size, Image.LANCZOS)

    # Choose output format
    if img.mode == "RGBA":
        fmt = "PNG"
        mime = "image/png"
    else:
        img = img.convert("RGB")
        fmt = "JPEG"
        mime = "image/jpeg"

    buf = io.BytesIO()
    img.save(buf, format=fmt, quality=85 if fmt == "JPEG" else None)
    data = buf.getvalue()

    return SlideImage(
        index=0,
        mime_type=mime,
        base64_data=base64.b64encode(data).decode("ascii"),
        width=img.size[0],
        height=img.size[1],
    )


def _infer_title_from_shapes(shapes) -> Optional[str]:
    """
    Pick the most likely visual 'title' of a slide when the deck doesn't use
    the title placeholder. Heuristic: among text shapes in the top half of
    the slide, prefer the one with the largest font size on its first non-
    empty paragraph; tie-break by smaller `top` (higher on the slide).
    """
    candidates = []  # (font_size_emu, top_emu, text)
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            inner = _infer_title_from_shapes(shape.shapes)
            if inner:
                candidates.append((0, 0, inner))
            continue
        if not shape.has_text_frame:
            continue
        try:
            top = shape.top if shape.top is not None else 0
        except Exception:
            top = 0
        for para in shape.text_frame.paragraphs:
            txt = (para.text or "").strip()
            if not txt or len(txt) > 120:
                continue
            # Skip section-number decorations like "01", "Section 2", "—"
            stripped = txt.replace(".", "").replace("-", "").replace("—", "").strip()
            if stripped.isdigit() and len(stripped) <= 3:
                continue
            size = 0
            for run in para.runs:
                if run.font and run.font.size:
                    size = max(size, int(run.font.size))
            candidates.append((size, top, txt))
            break  # only first non-empty paragraph per shape

    if not candidates:
        return None
    # Sort: larger font first, then smaller top (higher on slide), then shorter
    candidates.sort(key=lambda c: (-c[0], c[1], len(c[2])))
    return candidates[0][2]


def _walk_shapes(shapes, out_text, out_tables, out_charts, out_images):
    """Recursively walk shapes, including grouped shapes."""
    for shape in shapes:
        # Recurse into groups
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            _walk_shapes(shape.shapes, out_text, out_tables, out_charts, out_images)
            continue

        # Text
        if shape.has_text_frame:
            txt = "\n".join(p.text for p in shape.text_frame.paragraphs if p.text)
            if txt.strip():
                out_text.append(txt)

        # Tables
        if shape.has_table:
            tbl = shape.table
            rows = []
            for row in tbl.rows:
                rows.append([cell.text for cell in row.cells])
            out_tables.append(SlideTable(rows=rows))

        # Charts
        if shape.has_chart:
            try:
                chart = shape.chart
                ctype = str(chart.chart_type).split(".")[-1]
                series_descriptions = []
                for s in chart.series:
                    try:
                        values = list(s.values)
                    except Exception:
                        values = []
                    series_descriptions.append(
                        f"Series '{s.name}' with {len(values)} points; values={values[:20]}"
                    )
                desc = f"Chart type={ctype}. " + " | ".join(series_descriptions)
                out_charts.append(desc)
            except Exception as e:
                out_charts.append(f"Chart present (could not parse: {e})")

        # Pictures
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                img_blob = shape.image.blob
                normalized = _normalize_image(img_blob)
                if normalized is not None:
                    normalized.index = len(out_images)
                    out_images.append(normalized)
            except Exception:
                continue


def extract_slides(pptx_path: str) -> List[SlideContent]:
    """Extract structured content for every slide in the deck."""
    prs = Presentation(pptx_path)
    slides_out: List[SlideContent] = []

    for idx, slide in enumerate(prs.slides, start=1):
        title = ""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title = slide.shapes.title.text_frame.text.strip()

        text_parts: List[str] = []
        tables: List[SlideTable] = []
        charts: List[str] = []
        images: List[SlideImage] = []

        _walk_shapes(slide.shapes, text_parts, tables, charts, images)

        # Fallback: many decks don't use the title placeholder. Infer the title
        # from the first prominent text line on the slide.
        if not title:
            title = _infer_title_from_shapes(slide.shapes) or ""

        # Speaker notes
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()

        # Remove the title from generic text once if duplicated
        joined_text = "\n".join(t for t in text_parts if t)
        if title and joined_text.startswith(title):
            joined_text = joined_text[len(title):].lstrip("\n")

        slides_out.append(
            SlideContent(
                number=idx,
                title=title,
                text=joined_text,
                tables=tables,
                charts=charts,
                notes=notes,
                images=images,
            )
        )

    return slides_out
