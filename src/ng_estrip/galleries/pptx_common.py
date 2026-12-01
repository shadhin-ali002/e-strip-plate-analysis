"""Shared PowerPoint helpers: shapes, text, tables and embedded images."""
from __future__ import annotations

import tempfile
from pathlib import Path
from typing import List, Optional, Tuple

from PIL import Image as PILImage
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

FONT_NAME = "Calibri"
FONT_BODY = 16
FONT_HEADING = 28
FONT_LABEL = 12
_PPTX_TEMP_FILES: List[str] = []


def set_shape_fill(shape, rgb: RGBColor):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb


def add_rounded_rect(slide, left, top, width, height, fill_rgb, corner=0.1):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    set_shape_fill(shape, fill_rgb)
    shape.line.fill.background()
    try:
        shape.adjustments[0] = corner
    except Exception:
        pass
    return shape


def add_text_box(
    slide,
    left,
    top,
    width,
    height,
    text,
    font_size=None,
    bold=False,
    color=RGBColor(0x2C, 0x3E, 0x50),
    align=PP_ALIGN.LEFT,
    font_name=None,
):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(FONT_BODY if font_size is None else font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = FONT_NAME if font_name is None else font_name
    p.alignment = align
    return txBox


def blank_white_slide(prs: Presentation):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _prepare_image_for_pptx(image_path: Path, max_px: int = 6000) -> Tuple[str, float, float]:
    """Prepare image for PPTX embedding. Default max_px=6000 keeps near-original resolution
    for high-quality PDF export (size does not matter)."""
    img = PILImage.open(image_path)
    src_suffix = image_path.suffix.lower()
    keep_alpha = src_suffix == ".png" or img.mode in ("RGBA", "LA", "PA")

    if keep_alpha:
        if img.mode == "P":
            img = img.convert("RGBA")
        elif img.mode in ("LA", "PA"):
            img = img.convert("RGBA")
        elif img.mode != "RGBA":
            if img.mode != "RGB":
                img = img.convert("RGB")
    else:
        if img.mode in ("RGBA", "LA", "P", "PA"):
            background = PILImage.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            if img.mode in ("RGBA", "LA", "PA"):
                background.paste(img, mask=img.split()[-1])
            else:
                background.paste(img)
            img = background
        elif img.mode != "RGB":
            img = img.convert("RGB")

    w_px, h_px = img.size
    longest = max(w_px, h_px)
    if longest > max_px:
        scale = max_px / float(longest)
        new_size = (max(1, int(w_px * scale)), max(1, int(h_px * scale)))
        img = img.resize(new_size, PILImage.LANCZOS)
        w_px, h_px = img.size

    if keep_alpha and img.mode in ("RGBA", "RGB"):
        tmp = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
        tmp_path = tmp.name
        tmp.close()
        img.save(tmp_path, format="PNG", optimize=False)
    else:
        tmp = tempfile.NamedTemporaryFile(suffix=".jpg", delete=False)
        tmp_path = tmp.name
        tmp.close()
        if img.mode != "RGB":
            img = img.convert("RGB")
        # quality=98 + no chroma subsampling for near-original fidelity in PDF
        img.save(tmp_path, format="JPEG", quality=98, optimize=False, subsampling=0)

    # Keep until after Presentation.save so the package relationship stays valid
    _PPTX_TEMP_FILES.append(tmp_path)
    return tmp_path, w_px / 96.0, h_px / 96.0


def _cleanup_pptx_temp_files() -> None:
    """Remove temp images created for PPTX embedding (call only after prs.save)."""
    global _PPTX_TEMP_FILES
    for p in _PPTX_TEMP_FILES:
        try:
            Path(p).unlink(missing_ok=True)
        except Exception:
            pass
    _PPTX_TEMP_FILES = []


def _merge_row(table, row_idx: int, n_cols: int):
    """Merge all cells in a table row into one span (PowerPoint-safe).
    Must be called BEFORE styling; only style table.cell(row_idx, 0) afterwards.
    """
    if n_cols <= 1:
        return table.cell(row_idx, 0)
    origin = table.cell(row_idx, 0)
    origin.merge(table.cell(row_idx, n_cols - 1))
    return origin


def _style_cell(cell, text, *, size=14, bold=False, color=None, fill=None, align=PP_ALIGN.CENTER):
    """Center text both horizontally and vertically in every table cell."""
    cell.text = str(text)
    try:
        cell.margin_left = Inches(0.02)
        cell.margin_right = Inches(0.02)
        cell.margin_top = Inches(0.01)
        cell.margin_bottom = Inches(0.01)
    except Exception:
        pass
    tf = cell.text_frame
    tf.word_wrap = True
    for p in tf.paragraphs:
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.name = FONT_NAME
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        # do NOT set line_spacing (float multiples can trigger Office repair)
        if color is not None:
            p.font.color.rgb = color
    try:
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    except Exception:
        pass
    if fill is not None:
        try:
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
        except Exception:
            pass


def _hex_to_rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _style_table_cell(cell, text, *, size=11, bold=False, color=None, fill=None, align=PP_ALIGN.CENTER):
    cell.text = ""
    p = cell.text_frame.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    tf = cell.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = None
    except Exception:
        pass
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    try:
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    except Exception:
        pass


def _add_rounded_rect(slide, x, y, w, h, fill: RGBColor, line: Optional[RGBColor] = None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    set_shape_fill(shape, fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(1.25)
    try:
        shape.adjustments[0] = 0.18
    except Exception:
        pass
    return shape
