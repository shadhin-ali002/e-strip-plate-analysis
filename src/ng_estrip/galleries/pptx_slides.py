"""Individual PowerPoint slides."""
from __future__ import annotations

import logging
from pathlib import Path
from typing import Dict, List, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ng_estrip.core.constants import (
    ANTIBIOTIC_COLORS,
    ANTIBIOTIC_SHORT,
    CATEGORY_COLORS,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
    IMAGE_TYPE_ORDER,
    IMAGE_TYPE_RAW_JPG,
    IMAGE_TYPE_TITLES,
)
from ng_estrip.core.ids import (
    base_isolate_key,
    is_atcc_qc,
    natural_isolate_sort_key,
)
from ng_estrip.core.records import (
    BREAKPOINTS_DISPLAY,
    ComparisonRow,
    PlateRecord,
    _cat_abbrev,
    _is_junk_comparison_row,
    _is_match_stat_row,
    _match_stat_sort_key,
    _norm_vs_label,
    display_isolate_label,
)
from ng_estrip.galleries.pptx_common import (
    FONT_BODY,
    FONT_HEADING,
    FONT_LABEL,
    FONT_NAME,
    _merge_row,
    _prepare_image_for_pptx,
    _style_cell,
    add_rounded_rect,
    add_text_box,
    blank_white_slide,
    set_shape_fill,
)
from ng_estrip.io.photo_index import (
    strip_junk_suffixes,
)


def add_title_slide(prs: Presentation, n_images: int, n_abx: int, type_counts: Dict[str, int]):
    slide = blank_white_slide(prs)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.35))
    set_shape_fill(bar, RGBColor(0x1A, 0x52, 0x7A))
    bar.line.fill.background()

    add_text_box(
        slide, Inches(0.6), Inches(1.6), Inches(12), Inches(0.9),
        "MIC Info & Plate Images – All in One",
        font_size=FONT_HEADING, bold=True, color=RGBColor(0x1A, 0x52, 0x7A), align=PP_ALIGN.CENTER,
    )
    add_text_box(
        slide, Inches(0.6), Inches(2.5), Inches(12), Inches(0.4),
        "Neisseria gonorrhoeae  •  E-strip MIC  •  McFarland  •  Comparison",
        font_size=FONT_BODY, color=RGBColor(0x5D, 0x6D, 0x7E), align=PP_ALIGN.CENTER,
    )
    add_text_box(
        slide, Inches(0.6), Inches(3.1), Inches(12), Inches(0.4),
        f"{n_images} plates  •  {n_abx} antibiotics  •  "
        f"{sum(1 for t in IMAGE_TYPE_ORDER if type_counts.get(t, 0) > 0)} image type(s)",
        font_size=FONT_BODY, color=RGBColor(0x7F, 0x8C, 0x8D), align=PP_ALIGN.CENTER,
    )

    y = 3.8
    shown = 0
    for t in IMAGE_TYPE_ORDER:
        n = type_counts.get(t, 0)
        if n <= 0:
            continue  # do not list image types that are absent from this deck
        add_text_box(
            slide, Inches(2.0), Inches(y), Inches(9.3), Inches(0.35),
            f"{IMAGE_TYPE_TITLES[t]}   ({n} images)",
            font_size=14, color=RGBColor(0x2C, 0x3E, 0x50), align=PP_ALIGN.LEFT,
        )
        y += 0.4
        shown += 1
    if shown == 0:
        add_text_box(
            slide, Inches(2.0), Inches(y), Inches(9.3), Inches(0.35),
            "(No plate images counted for this deck)",
            font_size=14, color=RGBColor(0x7F, 0x8C, 0x8D), align=PP_ALIGN.LEFT,
        )

    bar2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.15), prs.slide_width, Inches(0.35))
    set_shape_fill(bar2, RGBColor(0x1A, 0x52, 0x7A))
    bar2.line.fill.background()


def add_deck_title_slide(
    prs: Presentation,
    title: str,
    subtitle: str,
    detail_lines: Optional[List[str]] = None,
):
    """Deck-specific title slide (no irrelevant image-type inventory)."""
    slide = blank_white_slide(prs)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.35))
    set_shape_fill(bar, RGBColor(0x1A, 0x52, 0x7A))
    bar.line.fill.background()

    add_text_box(
        slide, Inches(0.6), Inches(2.0), Inches(12), Inches(0.9),
        title,
        font_size=FONT_HEADING, bold=True, color=RGBColor(0x1A, 0x52, 0x7A), align=PP_ALIGN.CENTER,
    )
    add_text_box(
        slide, Inches(0.6), Inches(2.95), Inches(12), Inches(0.45),
        subtitle,
        font_size=FONT_BODY, color=RGBColor(0x5D, 0x6D, 0x7E), align=PP_ALIGN.CENTER,
    )
    y = 3.7
    for line in (detail_lines or []):
        add_text_box(
            slide, Inches(1.5), Inches(y), Inches(10.3), Inches(0.35),
            line,
            font_size=14, color=RGBColor(0x2C, 0x3E, 0x50), align=PP_ALIGN.CENTER,
        )
        y += 0.4

    bar2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.15), prs.slide_width, Inches(0.35))
    set_shape_fill(bar2, RGBColor(0x1A, 0x52, 0x7A))
    bar2.line.fill.background()


def add_breakpoints_slide(prs: Presentation):
    """Interpretive Categories and MIC Breakpoints table – start of every PPTX deck."""
    slide = blank_white_slide(prs)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.55))
    set_shape_fill(bar, RGBColor(0x1A, 0x52, 0x7A))
    bar.line.fill.background()
    add_text_box(
        slide, Inches(0.3), Inches(0.08), Inches(12.7), Inches(0.42),
        "Interpretive Categories and MIC Breakpoints, μg/mL  (CLSI M100-Ed36)",
        font_size=18, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    add_text_box(
        slide, Inches(0.3), Inches(0.65), Inches(12.7), Inches(0.35),
        "N. gonorrhoeae  •  Azithromycin & Cefepime = susceptible-only (above S → Nonsusceptible)  •  QC = ATCC 49226",
        font_size=12, color=RGBColor(0x5D, 0x6D, 0x7E), align=PP_ALIGN.LEFT,
    )

    headers = ["#", "Antimicrobial", "Abbrev", "S MIC", "I MIC", "R / NS MIC", "ATCC 49226 QC"]
    n_rows = 1 + len(BREAKPOINTS_DISPLAY)
    n_cols = len(headers)
    col_w = [
        Inches(0.55), Inches(2.4), Inches(1.1),
        Inches(1.5), Inches(1.5), Inches(1.7), Inches(2.8),
    ]
    table = slide.shapes.add_table(
        n_rows, n_cols, Inches(0.4), Inches(1.15), sum(col_w), Inches(0.42 * n_rows)
    ).table
    for ci, w in enumerate(col_w):
        table.columns[ci].width = w
    for ci, htxt in enumerate(headers):
        cell = table.cell(0, ci)
        cell.text = htxt
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(12)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)
            p.font.name = FONT_NAME
            p.alignment = PP_ALIGN.CENTER
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x1A, 0x52, 0x7A)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    for ri, rowdata in enumerate(BREAKPOINTS_DISPLAY):
        for ci, val in enumerate(rowdata):
            cell = table.cell(ri + 1, ci)
            cell.text = str(val)
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(12)
                p.font.name = FONT_NAME
                p.alignment = PP_ALIGN.CENTER
                p.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if ri % 2 == 1:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0xF4, 0xF6, 0xF7)

    add_text_box(
        slide, Inches(0.3), Inches(6.7), Inches(12.7), Inches(0.35),
        "Source: CLSI M100 Performance Standards for Antimicrobial Susceptibility Testing, 36th Edition.",
        font_size=11, color=RGBColor(0x7F, 0x8C, 0x8D), align=PP_ALIGN.LEFT,
    )


def add_section_slide(prs: Presentation, antibiotic: str, count: int, image_type: str = ""):
    slide = blank_white_slide(prs)
    color = ANTIBIOTIC_COLORS.get(antibiotic, RGBColor(0x2C, 0x3E, 0x50))
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(2.6), prs.slide_width, Inches(2.0))
    set_shape_fill(band, color)
    band.line.fill.background()
    add_text_box(
        slide, Inches(0.5), Inches(2.95), Inches(12.3), Inches(0.7), antibiotic,
        font_size=FONT_HEADING, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
    )
    subtitle = f"{count} plate image{'s' if count != 1 else ''}"
    if image_type:
        short = IMAGE_TYPE_TITLES.get(image_type, image_type)
        # shorten for subtitle
        if "Raw" in short:
            short = "Raw cropped JPG"
        elif "White" in short:
            short = "Circular white-bg JPG"
        elif "Transparent" in short:
            short = "Circular transparent PNG"
        subtitle = f"{subtitle}  •  {short}"
    add_text_box(
        slide, Inches(0.5), Inches(3.7), Inches(12.3), Inches(0.4),
        subtitle,
        font_size=FONT_BODY, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
    )


def add_mic_table_slide(prs: Presentation, antibiotic: str, plates: List[PlateRecord]):
    seen = set()
    rows_data: List[PlateRecord] = []
    for r in sorted(plates, key=lambda x: natural_isolate_sort_key(x.isolate)):
        k = base_isolate_key(r.isolate)
        if k in seen:
            continue
        seen.add(k)
        rows_data.append(r)

    # ~15 data rows fit at font 18 without overflowing the 7.5" slide
    max_rows_per_slide = 15
    chunks = [
        rows_data[i : i + max_rows_per_slide]
        for i in range(0, max(len(rows_data), 1), max_rows_per_slide)
    ]
    if not chunks:
        chunks = [[]]

    color = ANTIBIOTIC_COLORS.get(antibiotic, RGBColor(0x2C, 0x3E, 0x50))
    headers = ["Isolate ID", "McFarland", "Rounded E-strip MIC (µg/mL)", "Interpretation"]
    # Full-width table: left margin 0.4", right margin 0.4" on 13.333" slide → 12.533"
    col_widths = [Inches(3.8), Inches(2.6), Inches(3.0), Inches(3.133)]
    FONT_MIC_SUMMARY = 18

    for page_idx, chunk in enumerate(chunks):
        slide = blank_white_slide(prs)
        header = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.7)
        )
        set_shape_fill(header, color)
        header.line.fill.background()
        title = f"{antibiotic}  •  MIC Summary"
        if len(chunks) > 1:
            title += f"  ({page_idx + 1}/{len(chunks)})"
        add_text_box(
            slide, Inches(0.35), Inches(0.15), Inches(12), Inches(0.45), title,
            font_size=FONT_HEADING, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
        )

        n_rows = 1 + len(chunk)
        table_width = sum(c for c in col_widths)
        left = Inches(0.4)
        top = Inches(1.0)
        row_h = Inches(0.34)
        table = slide.shapes.add_table(n_rows, 4, left, top, table_width, row_h * n_rows).table

        for ci, w in enumerate(col_widths):
            table.columns[ci].width = w

        for ci, h in enumerate(headers):
            cell = table.cell(0, ci)
            cell.text = h
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(FONT_MIC_SUMMARY)
                p.font.bold = True
                p.font.color.rgb = RGBColor(255, 255, 255)
                p.font.name = FONT_NAME
                p.alignment = PP_ALIGN.CENTER
            cell.fill.solid()
            cell.fill.fore_color.rgb = color
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

        for ri, rec in enumerate(chunk):
            cat_full = rec.category or "Unknown"
            vals = [
                rec.isolate,
                rec.mcfarland if rec.mcfarland not in (None, "") else "—",
                rec.mic_value if rec.mic_value not in (None, "") else "—",
                _cat_abbrev(cat_full),
            ]
            cat_color = CATEGORY_COLORS.get(cat_full, CATEGORY_COLORS["Unknown"])
            for ci, val in enumerate(vals):
                cell = table.cell(ri + 1, ci)
                cell.text = str(val)
                for p in cell.text_frame.paragraphs:
                    p.font.size = Pt(FONT_MIC_SUMMARY)
                    p.font.name = FONT_NAME
                    p.alignment = PP_ALIGN.CENTER
                    if ci == 3:
                        p.font.bold = True
                        p.font.color.rgb = cat_color
                    else:
                        p.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                if ri % 2 == 1:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(0xF4, 0xF6, 0xF7)


def add_comparison_table_slide(
    prs: Presentation,
    antibiotic: str,
    rows: List[ComparisonRow],
):
    """Recorded AST and WGS comparison – placed right after MIC Summary."""
    # Drop SUMMARY / total only. KEEP Match (n) / Match (%) / Not_Match (n) / Not_Match (%).
    kept: List[ComparisonRow] = []
    for r in rows:
        if not r.isolate:
            continue
        str(r.isolate).strip().lower()
        if _is_match_stat_row(r.isolate):
            kept.append(r)
            continue
        if _is_junk_comparison_row(r.isolate):
            continue
        kept.append(r)
    # Isolate rows first (natural order), then Match/Not_Match footer in Excel order
    data_rows = [r for r in kept if not _is_match_stat_row(r.isolate)]
    stat_rows = sorted(
        [r for r in kept if _is_match_stat_row(r.isolate)],
        key=lambda r: _match_stat_sort_key(r.isolate),
    )
    rows = data_rows + stat_rows
    if not rows:
        return

    # Keep comparison tables fully on-slide at body font 14
    max_rows_per_slide = 10
    chunks = [
        rows[i : i + max_rows_per_slide]
        for i in range(0, max(len(rows), 1), max_rows_per_slide)
    ]
    color = ANTIBIOTIC_COLORS.get(antibiotic, RGBColor(0x2C, 0x3E, 0x50))
    short = ANTIBIOTIC_SHORT.get(antibiotic, antibiotic[:3].upper())
    headers = [
        "Isolate Id",
        "McFarland",
        f"EST_{short}_(μg/ml)",
        f"EST_{short}",
        f"DD_{short}",
        f"AD_{short}_(μg/ml)",
        f"AD_{short}",
        f"WGS_{short}",
        "EST_vs_DD",
        "EST_vs_AD",
        "AD_vs_DD",
        "EST_vs_WGS",
        "DD_vs_WGS",
        "AD_vs_WGS",
    ]
    # Same full-width margins as MIC Summary (left 0.4")
    col_w = [
        Inches(1.30), Inches(0.90), Inches(1.20), Inches(0.75),
        Inches(0.70), Inches(1.10), Inches(0.75), Inches(0.70),
        Inches(0.85), Inches(0.85), Inches(0.85),
        Inches(0.86), Inches(0.86), Inches(0.86),
    ]
    FONT_CMP = 14

    for page_idx, chunk in enumerate(chunks):
        slide = blank_white_slide(prs)
        header = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.65)
        )
        set_shape_fill(header, color)
        header.line.fill.background()
        title = f"Recorded AST and WGS comparison ({antibiotic})"
        if len(chunks) > 1:
            title += f"  ({page_idx + 1}/{len(chunks)})"
        add_text_box(
            slide, Inches(0.25), Inches(0.12), Inches(12.5), Inches(0.42), title,
            font_size=20, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
        )

        n_rows = 1 + len(chunk)
        table_width = sum(c for c in col_w)
        left = Inches(0.4)
        top = Inches(0.85)
        row_h = Inches(0.42)
        table = slide.shapes.add_table(n_rows, 14, left, top, table_width, row_h * n_rows).table

        for ci, w in enumerate(col_w):
            table.columns[ci].width = w

        for ci, h in enumerate(headers):
            cell = table.cell(0, ci)
            cell.text = h
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(11)
                p.font.bold = True
                p.font.color.rgb = RGBColor(255, 255, 255)
                p.font.name = FONT_NAME
                p.alignment = PP_ALIGN.CENTER
            cell.fill.solid()
            cell.fill.fore_color.rgb = color
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

        for ri, rec in enumerate(chunk):
            is_stat = _is_match_stat_row(rec.isolate)
            if is_stat:
                # Footer rows: show Excel numbers / percentages as-is (no Agree mapping)
                def _raw(v):
                    return str(v).strip() if v not in (None, "") else "—"
                vals = [
                    rec.isolate,
                    _raw(rec.mcfarland),
                    _raw(rec.est_mic),
                    _raw(rec.est_cat),
                    _raw(rec.dd_cat),
                    _raw(rec.ad_mic),
                    _raw(rec.ad_cat),
                    _raw(rec.wgs_cat),
                    _raw(rec.est_vs_dd),
                    _raw(rec.est_vs_ad),
                    _raw(rec.ad_vs_dd),
                    _raw(rec.est_vs_wgs),
                    _raw(rec.dd_vs_wgs),
                    _raw(rec.ad_vs_wgs),
                ]
            else:
                vals = [
                    rec.isolate,
                    rec.mcfarland or "—",
                    rec.est_mic or "—",
                    _cat_abbrev(rec.est_cat),
                    _cat_abbrev(rec.dd_cat),
                    rec.ad_mic or "—",
                    _cat_abbrev(rec.ad_cat),
                    _cat_abbrev(rec.wgs_cat),
                    _norm_vs_label(rec.est_vs_dd) if rec.est_vs_dd else "—",
                    _norm_vs_label(rec.est_vs_ad) if rec.est_vs_ad else "—",
                    _norm_vs_label(rec.ad_vs_dd) if rec.ad_vs_dd else "—",
                    _norm_vs_label(rec.est_vs_wgs) if rec.est_vs_wgs else "—",
                    _norm_vs_label(rec.dd_vs_wgs) if rec.dd_vs_wgs else "—",
                    _norm_vs_label(rec.ad_vs_wgs) if rec.ad_vs_wgs else "—",
                ]
            for ci, val in enumerate(vals):
                cell = table.cell(ri + 1, ci)
                cell.text = str(val)
                for p in cell.text_frame.paragraphs:
                    p.font.size = Pt(FONT_CMP)
                    p.font.name = FONT_NAME
                    p.alignment = PP_ALIGN.CENTER
                    p.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)
                    if ci in (3, 4, 6, 7):
                        full = {
                            "S": "Sensitive", "I": "Intermediate", "R": "Resistant",
                            "NS": "Nonsusceptible",
                        }.get(str(val), str(val))
                        p.font.bold = True
                        p.font.color.rgb = CATEGORY_COLORS.get(full, RGBColor(0x2C, 0x3E, 0x50))
                    if ci >= 8 and str(val).strip().lower() in {"agree", "not_agree", "notagree", "disagree"}:
                        p.font.bold = True
                        low = str(val).strip().lower().replace(" ", "").replace("_", "")
                        if low == "agree":
                            p.font.color.rgb = RGBColor(0x1E, 0x84, 0x49)
                        elif low in {"notagree", "disagree"}:
                            p.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                if ri % 2 == 1:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(0xF4, 0xF6, 0xF7)


def add_horizontal_basic_info(slide, rec: PlateRecord, row: Optional[ComparisonRow],
                              top: float = 6.28):
    """Horizontal Basic_Info strip (icon + label + value chips) across the bottom of a raw slide.
    icons stay large; heading labels 10.5 pt; strip lowered slightly toward slide bottom.
    Isolate shown without ABX suffix so long IDs (ATCC49226) fit on one line.
    """
    # Prefer clean isolate ID (no _SPC etc.) so chips stay single-line
    iso_show = strip_junk_suffixes(rec.isolate) or rec.isolate
    mcf = rec.mcfarland if rec.mcfarland not in (None, "") else "—"
    if mcf == "—" and row and row.mcfarland:
        mcf = row.mcfarland
    mic = rec.mic_value if rec.mic_value not in (None, "") else "—"
    if mic == "—" and row and row.est_mic:
        mic = row.est_mic
    cat = rec.category or "Unknown"
    dd_val = (row.dd_cat if row and row.dd_cat else "—") or "—"
    wgs_val = (row.wgs_cat if row and row.wgs_cat else "—") or "—"
    pop = (row.population if row and row.population else "—") or "—"
    stime = (row.study_time if row and row.study_time else "—") or "—"
    place = (row.place if row and row.place else "—") or "—"
    spect = (row.specimen_type if row and row.specimen_type else "—") or "—"

    values = [iso_show, mcf, mic, cat, dd_val, wgs_val, pop, stime, place, spect]

    def _rgb_hex(h: str) -> RGBColor:
        h = h.lstrip("#")
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    icon_dir = _find_basic_info_icons()
    n = len(BASIC_INFO_FIELDS_META)
    # Clear vertical separation: icon → label → value chip (no collapse)
    margin = 0.12
    usable = 13.333 - 2 * margin
    cell_w = usable / n
    # larger circles/icons and heading text; information (value) size unchanged
    CIRCLE_SZ = 0.40
    ICON_SZ = 0.28
    CHIP_H = 0.30
    y_icon = top
    y_label = top + CIRCLE_SZ + 0.03   # tight gap under larger icon
    y_chip = y_label + 0.22            # room for larger heading text
    FONT_LAB = 10.5                    # heading labels (slightly smaller than 12)
    FONT_VAL = 13                      # information text unchanged

    for i, ((lab, hex_c, icon_name, glyph), val) in enumerate(zip(BASIC_INFO_FIELDS_META, values)):
        cx = margin + i * cell_w + cell_w / 2
        fill = _rgb_hex(hex_c)
        circ = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(cx - CIRCLE_SZ / 2), Inches(y_icon),
            Inches(CIRCLE_SZ), Inches(CIRCLE_SZ),
        )
        set_shape_fill(circ, fill)
        circ.line.fill.background()
        icon_path = icon_dir / icon_name
        icon_drawn = False
        if icon_path.exists():
            try:
                slide.shapes.add_picture(
                    str(icon_path),
                    Inches(cx - ICON_SZ / 2), Inches(y_icon + (CIRCLE_SZ - ICON_SZ) / 2),
                    Inches(ICON_SZ), Inches(ICON_SZ),
                )
                icon_drawn = True
            except Exception:
                icon_drawn = False
        if not icon_drawn:
            # White glyph fallback so the coloured circle is never empty
            add_text_box(
                slide,
                Inches(cx - ICON_SZ / 2), Inches(y_icon + (CIRCLE_SZ - ICON_SZ) / 2 - 0.02),
                Inches(ICON_SZ), Inches(ICON_SZ + 0.04),
                glyph, font_size=14, bold=True, color=RGBColor(255, 255, 255),
                align=PP_ALIGN.CENTER,
            )
        add_text_box(
            slide, Inches(cx - cell_w / 2 + 0.01), Inches(y_label),
            Inches(cell_w - 0.02), Inches(0.20),
            lab, font_size=FONT_LAB, bold=True, color=RGBColor(0x47, 0x55, 0x69), align=PP_ALIGN.CENTER,
        )
        # Chip nearly full cell width so long isolate IDs stay on one line
        chip_w = cell_w - 0.06
        chip = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx - chip_w / 2), Inches(y_chip),
            Inches(chip_w), Inches(CHIP_H),
        )
        hh = hex_c.lstrip("#")
        r, g, b = int(hh[0:2], 16), int(hh[2:4], 16), int(hh[4:6], 16)
        pale = RGBColor(min(255, r + 180), min(255, g + 180), min(255, b + 180))
        set_shape_fill(chip, pale)
        chip.line.fill.background()
        try:
            chip.adjustments[0] = 0.35
        except Exception:
            pass
        # Value text — slightly smaller for very long strings so they stay single-line
        val_s = str(val) if val not in (None, "") else "—"
        val_sz = FONT_VAL if len(val_s) <= 12 else 11
        tb = add_text_box(
            slide, Inches(cx - chip_w / 2), Inches(y_chip),
            Inches(chip_w), Inches(CHIP_H),
            val_s, font_size=val_sz, bold=True, color=fill, align=PP_ALIGN.CENTER,
        )
        try:
            tb.text_frame.word_wrap = False
        except Exception:
            pass


def add_method_comparison_panel(slide, rec: PlateRecord, row: Optional[ComparisonRow]):
    """Raw-slide right panel:
    - Basic info 4×2 (left) | Method_Interpretation (title = first merged table row)
    - METHOD AGREEMENT MATRIX (title = first merged table row)
    - Sample Metadata (title = first merged table row)
    headings are part of the tables (not separate shapes); all tables stay inside the card.
    Body text 14.
    """
    # Card geometry — shorter from bottom so horizontal Basic_Info sits fully below the box
    x, y0 = Inches(6.30), Inches(1.00)
    w, h = Inches(6.70), Inches(4.95)

    # Soft shadow + card
    shadow = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x + Inches(0.02), y0 + Inches(0.03), w, h)
    shadow.fill.solid()
    shadow.fill.fore_color.rgb = RGBColor(0xBE, 0xC4, 0xC8)
    shadow.line.fill.background()
    try:
        shadow.adjustments[0] = 0.08
    except Exception:
        pass

    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y0, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0xF8, 0xFA, 0xFB)
    box.line.color.rgb = RGBColor(0xDA, 0xE0, 0xE4)
    try:
        box.adjustments[0] = 0.08
    except Exception:
        pass

    cat_color = CATEGORY_COLORS.get(rec.category, CATEGORY_COLORS["Unknown"])
    iso_show = strip_junk_suffixes(rec.isolate) or rec.isolate
    mcf = rec.mcfarland if rec.mcfarland not in (None, "") else "—"
    if mcf == "—" and row and row.mcfarland:
        mcf = row.mcfarland
    mic = rec.mic_value if rec.mic_value not in (None, "") else "—"
    if mic == "—" and row and row.est_mic:
        mic = row.est_mic
    cat = rec.category or "Unknown"

    BLUE = RGBColor(0x0F, 0x7E, 0xBF)
    DARK = RGBColor(0x2B, 0x3F, 0x50)
    MID = RGBColor(0x1F, 0x5B, 0x7E)
    GREEN = RGBColor(0x25, 0xAD, 0x60)
    LIGHT = RGBColor(0xEF, 0xF5, 0xF9)
    WHITE = RGBColor(255, 255, 255)
    BLACK = RGBColor(0x2A, 0x34, 0x3D)
    GRAY = RGBColor(0x63, 0x70, 0x7B)
    VERY_PALE = RGBColor(0xE4, 0xF6, 0xEC)
    CAT_PALE = RGBColor(0xE1, 0xF6, 0xEB)

    # Inner padding so tables never touch / overflow the card border
    pad = 0.16
    tbl_left = float(x.inches) + pad
    tbl_w = float(w.inches) - 2 * pad
    FONT_B = 14
    GAP = 0.10

    # ----- Side-by-side: Basic info (left) + Method_Interpretation (right) -----
    left_w = 2.70
    gap_mid = 0.10
    right_w = tbl_w - left_w - gap_mid

    # Basic info 4×2 (left) — shorter; Method_Interpretation (right) taller for 6 readable rows
    left_h = 1.20
    method_h = 1.55
    info_h = method_h  # vertical advance uses the taller of the two
    mat_h = 1.55
    d_h = 0.78
    # vertically center the whole table stack inside the card
    content_h = info_h + GAP + mat_h + GAP + d_h
    inner_h = float(h.inches) - 2 * pad
    top_gap = max(pad, (inner_h - content_h) / 2.0)
    y = float(y0.inches) + top_gap
    info_tbl = slide.shapes.add_table(4, 2, Inches(tbl_left), Inches(y), Inches(left_w), Inches(left_h)).table
    info_tbl.columns[0].width = Inches(1.25)
    info_tbl.columns[1].width = Inches(1.45)
    info_data = [
        ("ISOLATE", iso_show, WHITE, BLUE, WHITE),
        ("McFarland", mcf, LIGHT, WHITE, BLACK),
        ("Rounded E-strip MIC (µg/mL)", mic, LIGHT, WHITE, BLACK),
        ("CATEGORY", cat, WHITE, CAT_PALE, GREEN if str(cat).lower() in {"sensitive", "susceptible", "in range"} else cat_color),
    ]
    for ri, (lab, val, fa, fb, cb) in enumerate(info_data):
        _style_cell(info_tbl.cell(ri, 0), lab, size=FONT_B, bold=True, color=DARK, fill=fa)
        _style_cell(info_tbl.cell(ri, 1), val, size=FONT_B, bold=True,
                    color=(WHITE if ri == 0 else cb), fill=fb)

    # Method values
    est_mic = (row.est_mic if row and row.est_mic else rec.mic_value) or "—"
    est_cat = (row.est_cat if row and row.est_cat else rec.category) or "—"
    ad_mic = (row.ad_mic if row and row.ad_mic else "—") or "—"
    ad_cat = (row.ad_cat if row and row.ad_cat else "—") or "—"
    dd_cat = (row.dd_cat if row and row.dd_cat else "—") or "—"
    wgs_cat = (row.wgs_cat if row and row.wgs_cat else "—") or "—"

    def _cat_display(c):
        c = (c or "—").strip()
        low = c.lower().replace("-", " ").replace("_", " ")
        if low in {"in range", "within range", "inrange", "withinrange"}:
            return "In Range"
        if low in {"out of range", "outofrange", "out of range"}:
            return "Out of Range"
        return c

    method_values = [
        ("EST", str(est_mic), _cat_display(est_cat)),
        ("AD", str(ad_mic), _cat_display(ad_cat)),
        ("DD", "—", _cat_display(dd_cat)),
        ("WGS", "—", _cat_display(wgs_cat)),
    ]

    # Method_Interpretation: title is FIRST ROW of the table (merged), not a separate shape
    m_left = tbl_left + left_w + gap_mid
    m_tbl = slide.shapes.add_table(
        6, 3, Inches(m_left), Inches(y), Inches(right_w), Inches(method_h)
    ).table
    # Content-aware widths: Method/MIC need less space; Category needs more (e.g. "In Range")
    col0_w = right_w * 0.22
    col1_w = right_w * 0.26
    col2_w = right_w * 0.52
    m_tbl.columns[0].width = Inches(col0_w)
    m_tbl.columns[1].width = Inches(col1_w)
    m_tbl.columns[2].width = Inches(col2_w)
    # Row 0 = section heading (merged across all columns)
    _merge_row(m_tbl, 0, 3)
    _style_cell(m_tbl.cell(0, 0), "Method_Interpretation", size=14, bold=True, color=WHITE, fill=DARK)
    # Row 1 = column headers
    for ci, htxt in enumerate(("Method", "MIC", "Category")):
        _style_cell(m_tbl.cell(1, ci), htxt, size=FONT_B, bold=True, color=WHITE, fill=MID)
    # Rows 2–5 = EST / AD / DD / WGS
    for ri, (method, result, category) in enumerate(method_values):
        fill = LIGHT if ri % 2 == 0 else WHITE
        cat_c = CATEGORY_COLORS.get(category, CATEGORY_COLORS["Unknown"])
        if category in {"—", "", "Unknown"}:
            cat_c = BLACK
        _style_cell(m_tbl.cell(ri + 2, 0), method, size=FONT_B, bold=True, color=DARK, fill=fill)
        _style_cell(m_tbl.cell(ri + 2, 1), result, size=FONT_B, bold=False, color=BLACK, fill=fill)
        _style_cell(m_tbl.cell(ri + 2, 2), category, size=FONT_B, bold=True, color=cat_c, fill=fill)

    y += info_h + GAP

    # ----- METHOD AGREEMENT MATRIX: title = first (merged) table row -----
    methods = ["EST", "AD", "DD", "WGS"]
    cats = {
        "EST": _cat_display(est_cat),
        "AD": _cat_display(ad_cat),
        "DD": _cat_display(dd_cat),
        "WGS": _cat_display(wgs_cat),
    }

    def _agree_mark(a: str, b: str) -> str:
        a = (a or "").strip()
        b = (b or "").strip()
        if not a or not b or a in {"—", "-", "Unknown"} or b in {"—", "-", "Unknown"}:
            return "—"
        return "✓" if a.lower() == b.lower() else "✗"

    mat_w = tbl_w
    mat_h = 1.55
    # 6 rows: title + col headers + 4 method rows
    mat = slide.shapes.add_table(
        6, 5, Inches(tbl_left), Inches(y), Inches(mat_w), Inches(mat_h)
    ).table
    col_w = mat_w / 5.0
    for j in range(5):
        mat.columns[j].width = Inches(col_w)
    # Row 0 = section heading (merged)
    _merge_row(mat, 0, 5)
    _style_cell(mat.cell(0, 0), "METHOD AGREEMENT MATRIX", size=14, bold=True, color=WHITE, fill=MID)
    # Row 1 = column headers
    for j, htxt in enumerate(["", "EST", "AD", "DD", "WGS"]):
        _style_cell(mat.cell(1, j), htxt, size=14, bold=True, color=WHITE, fill=DARK)
    # Rows 2–5 = pairwise agreement
    for i, m in enumerate(methods):
        _style_cell(mat.cell(i + 2, 0), m, size=14, bold=True, color=DARK, fill=LIGHT)
        for j, n in enumerate(methods):
            if i == j:
                _style_cell(mat.cell(i + 2, j + 1), "—", size=14, bold=True, color=GRAY, fill=WHITE)
            else:
                mark = _agree_mark(cats[m], cats[n])
                if mark == "✓":
                    _style_cell(mat.cell(i + 2, j + 1), mark, size=14, bold=True, color=GREEN, fill=VERY_PALE)
                elif mark == "✗":
                    _style_cell(mat.cell(i + 2, j + 1), mark, size=14, bold=True,
                                color=RGBColor(0xC0, 0x39, 0x2B), fill=RGBColor(0xFB, 0xD5, 0xD5))
                else:
                    _style_cell(mat.cell(i + 2, j + 1), mark, size=14, bold=True, color=GRAY, fill=WHITE)

    y += mat_h + GAP

    # ----- Sample Metadata: title = first (merged) table row -----
    pop = (row.population if row and row.population else "—") or "—"
    stime = (row.study_time if row and row.study_time else "—") or "—"
    place = (row.place if row and row.place else "—") or "—"
    spect = (row.specimen_type if row and row.specimen_type else "—") or "—"

    d_h = 0.78
    # Ensure demographics end above card bottom
    max_y = float(y0.inches) + float(h.inches) - pad - d_h
    if y > max_y:
        y = max_y
    # 3 rows: title + headers + values
    d_tbl = slide.shapes.add_table(
        3, 4, Inches(tbl_left), Inches(y), Inches(tbl_w), Inches(d_h)
    ).table
    # Content-aware widths: Population small, Collection_Time medium,
    # Collection_Site medium-large, Specimen_Type largest
    d_tbl.columns[0].width = Inches(tbl_w * 0.16)
    d_tbl.columns[1].width = Inches(tbl_w * 0.24)
    d_tbl.columns[2].width = Inches(tbl_w * 0.26)
    d_tbl.columns[3].width = Inches(tbl_w * 0.34)
    _merge_row(d_tbl, 0, 4)
    _style_cell(d_tbl.cell(0, 0), "Sample Metadata", size=14, bold=True, color=WHITE, fill=MID)
    for ci, htxt in enumerate(("Population", "Collection_Time", "Collection_Site", "Specimen_Type")):
        _style_cell(d_tbl.cell(1, ci), htxt, size=14, bold=True, color=WHITE, fill=DARK)
    for ci, val in enumerate((pop, stime, place, spect)):
        _style_cell(d_tbl.cell(2, ci), val if val else "—", size=FONT_B, bold=True,
                    color=DARK, fill=LIGHT)


def add_plate_slide(
    prs: Presentation,
    rec: PlateRecord,
    panel_side: str = "right",
    comparison_row: Optional[ComparisonRow] = None,
    show_method_comparison: bool = False,
):

    slide = blank_white_slide(prs)
    color = ANTIBIOTIC_COLORS.get(rec.antibiotic, RGBColor(0x2C, 0x3E, 0x50))
    cat_color = CATEGORY_COLORS.get(rec.category, CATEGORY_COLORS["Unknown"])
    panel_side = (panel_side or "right").lower()
    if panel_side not in ("left", "right"):
        panel_side = "right"

    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.85))
    set_shape_fill(header, color)
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.18), Inches(9), Inches(0.55), rec.antibiotic,
        font_size=FONT_HEADING, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    add_rounded_rect(slide, Inches(10.6), Inches(0.18), Inches(2.2), Inches(0.5), cat_color, corner=0.25)
    add_text_box(
        slide, Inches(10.6), Inches(0.22), Inches(2.2), Inches(0.45), rec.category.upper(),
        font_size=FONT_BODY, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
    )

    use_cmp = bool(
        show_method_comparison
        and rec.image_type == IMAGE_TYPE_RAW_JPG
        and panel_side == "right"
    )

    if use_cmp:
        # Image left, comparison box right — slightly smaller so horizontal Basic_Info fits bottom
        max_w, max_h = Inches(5.95), Inches(5.00)
        img_top = Inches(1.00)
        img_left = Inches(0.25)
    else:
        panel_w = Inches(3.5)
        max_w, max_h = Inches(8.8), Inches(5.5)
        img_top = Inches(1.1)
        if panel_side == "left":
            panel_left = Inches(0.35)
            img_left = Inches(4.0)
        else:
            panel_left = Inches(9.6)
            img_left = Inches(0.5)

    fmt_tag = rec.image_path.suffix.upper().lstrip(".")
    if rec.image_type == IMAGE_TYPE_RAW_JPG:
        type_tag = "Raw JPG"
    elif rec.image_type == IMAGE_TYPE_CIRCULAR_WHITE_JPG:
        type_tag = "Circular white-bg"
    else:
        type_tag = "Circular PNG"

    tmp_img = None
    try:
        tmp_img, nat_w, nat_h = _prepare_image_for_pptx(rec.image_path)
        scale = min(max_w.inches / nat_w, max_h.inches / nat_h, 1.0)
        disp_w = Inches(nat_w * scale)
        disp_h = Inches(nat_h * scale)
        # keep EMU Length objects (do not cast to bare int → avoids Office repair)
        left = img_left + (max_w - disp_w) / 2
        top = img_top + (max_h - disp_h) / 2
        slide.shapes.add_picture(tmp_img, left, top, width=disp_w, height=disp_h)
        # temp file kept until after prs.save() via _PPTX_TEMP_FILES
    except Exception as e:
        logging.warning("Could not embed image %s: %s", rec.image_path.name, e)
        add_text_box(
            slide, img_left, img_top, max_w, Inches(1),
            f"[Image load error]\n{rec.image_path.name}",
            font_size=FONT_BODY, color=RGBColor(0xC0, 0x39, 0x2B),
        )

    if use_cmp:
        # Comparison panel (tables) + horizontal Basic_Info strip at bottom
        add_method_comparison_panel(slide, rec, comparison_row)
        # strip slightly lower toward slide bottom; icons large; headings 10.5 pt
        add_horizontal_basic_info(slide, rec, comparison_row, top=6.28)
        return

    # Fallback simple info panel (non-raw or left panel)
    y = 1.3
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.28), "ISOLATE", font_size=FONT_LABEL, bold=True, color=RGBColor(0x7F, 0x8C, 0x8D))
    y += 0.28
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.4), display_isolate_label(rec), font_size=FONT_BODY, bold=True, color=RGBColor(0x2C, 0x3E, 0x50))
    y += 0.55
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.28), "McFarland", font_size=FONT_LABEL, bold=True, color=RGBColor(0x7F, 0x8C, 0x8D))
    y += 0.28
    mcf_display = rec.mcfarland if rec.mcfarland not in (None, "") else "—"
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.4), str(mcf_display), font_size=FONT_BODY, bold=True, color=RGBColor(0x2C, 0x3E, 0x50))
    y += 0.55
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.28), "Rounded E-strip MIC (µg/mL)", font_size=FONT_LABEL, bold=True, color=RGBColor(0x7F, 0x8C, 0x8D))
    y += 0.28
    mic_display = rec.mic_value if rec.mic_value not in (None, "") else "—"
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.45), str(mic_display), font_size=FONT_BODY, bold=True, color=color)
    y += 0.6
    add_text_box(slide, panel_left, Inches(y), panel_w, Inches(0.28), "CATEGORY", font_size=FONT_LABEL, bold=True, color=RGBColor(0x7F, 0x8C, 0x8D))
    y += 0.3
    add_rounded_rect(slide, panel_left, Inches(y), Inches(2.4), Inches(0.5), cat_color, corner=0.2)
    add_text_box(
        slide, panel_left, Inches(y + 0.05), Inches(2.4), Inches(0.45), rec.category,
        font_size=FONT_BODY, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
    )
    y += 0.7
    add_text_box(
        slide, panel_left, Inches(y), panel_w, Inches(0.35), f"Type: {type_tag}",
        font_size=FONT_LABEL, bold=True, color=RGBColor(0x5D, 0x6D, 0x7E),
    )
    y += 0.35
    add_text_box(
        slide, panel_left, Inches(y), panel_w, Inches(0.35), f"Format: {fmt_tag}",
        font_size=FONT_LABEL, bold=True, color=RGBColor(0x5D, 0x6D, 0x7E),
    )
    y += 0.35
    add_text_box(
        slide, panel_left, Inches(y), panel_w, Inches(0.55), f"File: {rec.image_path.name}",
        font_size=FONT_LABEL, color=RGBColor(0x95, 0xA5, 0xA6),
    )


def _find_basic_info_icons():
    return Path(__file__).resolve().parents[1] / 'Basic_Info_Icons'


BASIC_INFO_FIELDS_META = [
    # label, color_hex, icon_name, unicode_fallback
    ("Isolate",       "2563EB", "icon_00.png", "🧪"),
    ("McFarland",     "059669", "icon_01.png", "⚗️"),
    ("Rounded E-strip MIC (µg/mL)",   "7C3AED", "icon_02.png", "💉"),
    ("Category",      "D97706", "icon_03.png", "🏷"),
    ("DD",            "0D9488", "icon_04.png", "◎"),
    ("WVGS",          "DB2777", "icon_05.png", "🧬"),
    ("Population",    "4F46E5", "icon_06.png", "👥"),
    ("Collection_Time","2563EB", "icon_07.png", "📅"),
    ("Collection_Site", "0D9488", "icon_08.png", "📍"),
    ("Specimen_Type", "7C3AED", "icon_09.png", "🦠"),
]


def add_dual_circular_slide(
    prs: Presentation,
    white_rec: Optional[PlateRecord],
    png_rec: Optional[PlateRecord],
    info_rec: PlateRecord,
    comparison_row: Optional[ComparisonRow] = None,
):
    """Dual circular images + centered Basic_Info vertical panel
    Uses the same vertical card layout as the other isolate summaries.
    Body text size 14. Image frame 5.00\" × 4.72\".
    """
    slide = blank_white_slide(prs)
    color = ANTIBIOTIC_COLORS.get(info_rec.antibiotic, RGBColor(0x2C, 0x3E, 0x50))
    cat_color = CATEGORY_COLORS.get(info_rec.category, CATEGORY_COLORS["Unknown"])

    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.85))
    set_shape_fill(header, color)
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.18), Inches(9), Inches(0.55), info_rec.antibiotic,
        font_size=FONT_HEADING, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    add_rounded_rect(slide, Inches(10.6), Inches(0.18), Inches(2.2), Inches(0.5), cat_color, corner=0.25)
    add_text_box(
        slide, Inches(10.6), Inches(0.22), Inches(2.2), Inches(0.45), info_rec.category.upper(),
        font_size=FONT_BODY, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
    )

    # Images: 5.00" tall × 4.72" wide
    img_w = Inches(4.72)
    img_h = Inches(5.00)
    img_top = Inches(1.15)
    left_img_left = Inches(0.12)
    right_img_left = Inches(8.48)

    def _place(rec: Optional[PlateRecord], left, caption: str):
        if rec is None:
            add_text_box(
                slide, left, img_top + Inches(2.0), img_w, Inches(0.6),
                f"[{caption} missing]",
                font_size=14, color=RGBColor(0x95, 0xA5, 0xA6), align=PP_ALIGN.CENTER,
            )
            return
        tmp = None
        try:
            tmp, nat_w, nat_h = _prepare_image_for_pptx(rec.image_path)
            scale = min(img_w.inches / nat_w, img_h.inches / nat_h, 1.0)
            disp_w = Inches(nat_w * scale)
            disp_h = Inches(nat_h * scale)
            # EMU Length objects only (no bare int)
            x = left + (img_w - disp_w) / 2
            y = img_top + (img_h - disp_h) / 2
            slide.shapes.add_picture(tmp, x, y, width=disp_w, height=disp_h)
            # temp kept until after prs.save() via _PPTX_TEMP_FILES
        except Exception as e:
            logging.warning("Dual-slide image skip %s: %s", rec.image_path.name, e)

    _place(white_rec, left_img_left, "WhiteBG JPG")
    _place(png_rec, right_img_left, "Transparent PNG")

    # ----- Basic_Info vertical panel (center) -----
    row = comparison_row
    # Always keep Isolate_ABX (e.g. ATCC49226_SPC) for all 8 antibiotics
    iso_show = display_isolate_label(info_rec)
    mcf = info_rec.mcfarland if info_rec.mcfarland not in (None, "") else "—"
    if mcf == "—" and row and row.mcfarland:
        mcf = row.mcfarland
    mic = info_rec.mic_value if info_rec.mic_value not in (None, "") else "—"
    if mic == "—" and row and row.est_mic:
        mic = row.est_mic
    cat = info_rec.category or "Unknown"
    dd_val = (row.dd_cat if row and row.dd_cat else "—") or "—"
    wgs_val = (row.wgs_cat if row and row.wgs_cat else "—") or "—"
    pop = (row.population if row and row.population else "—") or "—"
    stime = (row.study_time if row and row.study_time else "—") or "—"
    place = (row.place if row and row.place else "—") or "—"
    spect = (row.specimen_type if row and row.specimen_type else "—") or "—"

    values = [iso_show, mcf, mic, cat, dd_val, wgs_val, pop, stime, place, spect]

    def _rgb_hex(h: str) -> RGBColor:
        h = h.lstrip("#")
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    PANEL_CX = 6.665  # slide center
    # For ATCC isolates only: widen text column and push side icons/bars outward
    # so ATCC49226_SPC / ATCC49226_CRO etc. fit on one line
    _is_atcc = is_atcc_qc(info_rec.isolate) or "ATCC49226" in str(iso_show).upper()
    if _is_atcc:
        TEXT_W = 2.45
        CIRCLE_SZ = 0.26
        ICON_SZ = 0.16
        BAR_W, BAR_H = 0.045, 0.28
        side_gap = 0.14  # extra space between text and side icons
    else:
        TEXT_W = 1.90
        CIRCLE_SZ = 0.28
        ICON_SZ = 0.17
        BAR_W, BAR_H = 0.050, 0.30
        side_gap = 0.08
    TEXT_X = PANEL_CX - TEXT_W / 2
    LEFT_CIRCLE_X = TEXT_X - side_gap - CIRCLE_SZ
    LEFT_BAR_X = LEFT_CIRCLE_X - 0.08 - BAR_W
    RIGHT_CIRCLE_X = TEXT_X + TEXT_W + side_gap
    RIGHT_BAR_X = RIGHT_CIRCLE_X + CIRCLE_SZ + 0.08
    LEFT_ICON_X = LEFT_CIRCLE_X + (CIRCLE_SZ - ICON_SZ) / 2
    RIGHT_ICON_X = RIGHT_CIRCLE_X + (CIRCLE_SZ - ICON_SZ) / 2

    # Header badge — text vertically centered in the rounded box
    HDR_W, HDR_H = 2.30, 0.38
    HDR_L = PANEL_CX - HDR_W / 2
    HDR_T = 1.02
    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(HDR_L), Inches(HDR_T), Inches(HDR_W), Inches(HDR_H)
    )
    set_shape_fill(badge, RGBColor(0x1E, 0x3A, 0x8A))
    badge.line.fill.background()
    try:
        badge.adjustments[0] = 0.35
    except Exception:
        pass
    # Text box matches badge size; centered horizontally (no raw XML edits — avoids PPTX repair)
    tb_hdr = add_text_box(
        slide, Inches(HDR_L), Inches(HDR_T + 0.04), Inches(HDR_W), Inches(HDR_H - 0.06),
        "Basic_Info", font_size=16, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
    )
    try:
        tb_hdr.text_frame.word_wrap = False
        for _p in tb_hdr.text_frame.paragraphs:
            _p.space_before = Pt(0)
            _p.space_after = Pt(0)
    except Exception:
        pass

    icon_dir = _find_basic_info_icons()
    ROW0_T = 1.50
    # Slightly more space between each information section
    ROW_H = 0.56
    FONT_LABEL = 14
    FONT_VALUE = 16

    for i, ((lab, hex_c, icon_name, glyph), val) in enumerate(zip(BASIC_INFO_FIELDS_META, values)):
        y = ROW0_T + i * ROW_H
        fill = _rgb_hex(hex_c)
        # Left accent bar
        bar_l = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(LEFT_BAR_X), Inches(y), Inches(BAR_W), Inches(BAR_H)
        )
        set_shape_fill(bar_l, fill)
        bar_l.line.fill.background()
        # Left circle + icon
        circ_l = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(LEFT_CIRCLE_X), Inches(y + 0.01), Inches(CIRCLE_SZ), Inches(CIRCLE_SZ)
        )
        set_shape_fill(circ_l, fill)
        circ_l.line.fill.background()
        icon_path = icon_dir / icon_name
        if icon_path.exists():
            try:
                slide.shapes.add_picture(
                    str(icon_path), Inches(LEFT_ICON_X), Inches(y + 0.01 + 0.05),
                    Inches(ICON_SZ), Inches(ICON_SZ),
                )
            except Exception:
                add_text_box(slide, Inches(LEFT_ICON_X), Inches(y + 0.02), Inches(ICON_SZ), Inches(ICON_SZ),
                             glyph, font_size=10, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER)
        else:
            add_text_box(slide, Inches(LEFT_ICON_X), Inches(y + 0.02), Inches(ICON_SZ), Inches(ICON_SZ),
                         glyph, font_size=10, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER)

        # Label + value (center) — 14 / 16; no wrap so long IDs stay on one line
        add_text_box(
            slide, Inches(TEXT_X), Inches(y - 0.02), Inches(TEXT_W), Inches(0.18),
            lab, font_size=FONT_LABEL, bold=False, color=RGBColor(0x64, 0x74, 0x8B), align=PP_ALIGN.CENTER,
        )
        val_s = str(val) if val not in (None, "") else "—"
        # Keep full Isolate_ABX; shrink font slightly only for very long IDs so one line fits
        if len(val_s) <= 11:
            vsz = FONT_VALUE
        elif len(val_s) <= 14:
            vsz = 14
        else:
            vsz = 12
        tb = add_text_box(
            slide, Inches(TEXT_X), Inches(y + 0.16), Inches(TEXT_W), Inches(0.28),
            val_s, font_size=vsz, bold=True, color=fill, align=PP_ALIGN.CENTER,
        )
        try:
            tb.text_frame.word_wrap = False
        except Exception:
            pass

        # Right circle + icon
        circ_r = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(RIGHT_CIRCLE_X), Inches(y + 0.01), Inches(CIRCLE_SZ), Inches(CIRCLE_SZ)
        )
        set_shape_fill(circ_r, fill)
        circ_r.line.fill.background()
        if icon_path.exists():
            try:
                slide.shapes.add_picture(
                    str(icon_path), Inches(RIGHT_ICON_X), Inches(y + 0.01 + 0.05),
                    Inches(ICON_SZ), Inches(ICON_SZ),
                )
            except Exception:
                pass
        # Right accent bar
        bar_r = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(RIGHT_BAR_X), Inches(y), Inches(BAR_W), Inches(BAR_H)
        )
        set_shape_fill(bar_r, fill)
        bar_r.line.fill.background()
