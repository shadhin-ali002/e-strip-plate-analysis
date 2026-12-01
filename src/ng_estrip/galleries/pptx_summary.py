"""Summary deck of the best plates plus the QC strain."""
from __future__ import annotations

import logging
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image as PILImage
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

from ng_estrip.core.constants import (
    ANTIBIOTIC_ORDER,
    ANTIBIOTIC_SHORT,
    CATEGORY_COLORS,
    IMAGE_TYPE_CIRCULAR_PNG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
    IMAGE_TYPE_RAW_JPG,
)
from ng_estrip.core.ids import (
    base_isolate_key,
    is_atcc_qc,
)
from ng_estrip.core.records import (
    ComparisonRow,
    PlateRecord,
    _cat_abbrev,
    _norm_vs_label,
    _pair_agree,
    build_comparison_index,
    get_comparison_row,
)
from ng_estrip.galleries.pptx_common import (
    _cleanup_pptx_temp_files,
    _style_cell,
    add_text_box,
    blank_white_slide,
    set_shape_fill,
)
from ng_estrip.galleries.pptx_slides import (
    add_breakpoints_slide,
    add_dual_circular_slide,
    add_plate_slide,
    add_section_slide,
)
from ng_estrip.io.photo_index import (
    strip_junk_suffixes,
)


def _score_image_clarity(path: Path) -> float:
    """
    Heuristic quality score for a plate photo (higher = better for thesis).
    Favours: large resolution, near-square aspect (circular crops), file size.
    Does not require OpenCV – uses PIL only.
    """
    try:
        if not path or not Path(path).exists():
            return 0.0
        p = Path(path)
        size_kb = p.stat().st_size / 1024.0
        with PILImage.open(p) as im:
            w, h = im.size
        if w < 200 or h < 200:
            return 0.0
        mp = (w * h) / 1_000_000.0
        aspect = min(w, h) / max(w, h)  # 1.0 = square (ideal for centered circular)
        # Prefer ≥1 MP, square-ish, and substantial file (less compression)
        score = (min(mp, 8.0) * 12.0) + (aspect * 25.0) + min(size_kb / 80.0, 20.0)
        return float(score)
    except Exception:
        return 0.0


def select_thesis_isolates(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    n_best: int = 3,
) -> Tuple[str, List[str], Dict[str, float]]:
    """
    Always include ATCC49226. Choose *n_best* clinical isolates by:
      - completeness of image types (Raw + WhiteBG + PNG) across 8 antibiotics
      - image clarity / strip-centering proxy (resolution + square aspect)
      - MIC + McFarland + comparison-row completeness
    Returns (atcc_key, [best_iso_keys], scores).
    """
    # Group records: iso_key → abx → image_type → PlateRecord
    by_iso: Dict[str, Dict[str, Dict[str, PlateRecord]]] = defaultdict(lambda: defaultdict(dict))
    display: Dict[str, str] = {}
    for r in records:
        k = base_isolate_key(r.isolate)
        by_iso[k][r.antibiotic][r.image_type] = r
        prev = display.get(k)
        if prev is None or len(r.isolate) < len(prev):
            display[k] = r.isolate

    # Comparison completeness per isolate
    comp_count: Dict[str, int] = defaultdict(int)
    for abx, rows in comparison.items():
        for row in rows:
            ik = base_isolate_key(row.isolate)
            filled = sum(
                1 for v in (
                    row.est_mic, row.est_cat, row.ad_mic, row.ad_cat,
                    row.dd_cat, row.wgs_cat, row.mcfarland,
                )
                if v and str(v).strip() not in {"", "—", "-", "Unknown"}
            )
            comp_count[ik] += filled

    scores: Dict[str, float] = {}
    for iso_key, abx_map in by_iso.items():
        if is_atcc_qc(iso_key):
            scores[iso_key] = 1e6  # always rank first; forced inclusion
            continue
        score = 0.0
        n_abx_with_raw = 0
        n_abx_full_types = 0
        clarity_sum = 0.0
        n_clarity = 0
        for abx in ANTIBIOTIC_ORDER:
            tmap = abx_map.get(abx, {})
            if not tmap:
                continue
            has_raw = IMAGE_TYPE_RAW_JPG in tmap
            has_w = IMAGE_TYPE_CIRCULAR_WHITE_JPG in tmap
            has_p = IMAGE_TYPE_CIRCULAR_PNG in tmap
            if has_raw:
                n_abx_with_raw += 1
            if has_raw and has_w and has_p:
                n_abx_full_types += 1
            # Prefer circular/raw clarity
            for itype in (IMAGE_TYPE_RAW_JPG, IMAGE_TYPE_CIRCULAR_PNG, IMAGE_TYPE_CIRCULAR_WHITE_JPG):
                rec = tmap.get(itype)
                if rec is not None:
                    c = _score_image_clarity(rec.image_path)
                    clarity_sum += c
                    n_clarity += 1
                    # MIC / McF bonus
                    if rec.mic_value and str(rec.mic_value).strip() not in {"", "—"}:
                        score += 3.0
                    if rec.mcfarland and str(rec.mcfarland).strip() not in {"", "—"}:
                        score += 2.0
                    if rec.category and rec.category not in {"", "Unknown"}:
                        score += 1.5
        score += n_abx_with_raw * 18.0
        score += n_abx_full_types * 28.0
        if n_clarity:
            score += clarity_sum / n_clarity
        score += min(comp_count.get(iso_key, 0), 80) * 0.35
        # Prefer isolates covering more antibiotics
        score += len(abx_map) * 8.0
        scores[iso_key] = score

    # ATCC key (prefer exact match)
    atcc_key = None
    for k in by_iso:
        if is_atcc_qc(k):
            atcc_key = k
            break
    if atcc_key is None:
        atcc_key = "ATCC49226"

    clinical = [
        (k, sc) for k, sc in scores.items()
        if k != atcc_key and not is_atcc_qc(k)
    ]
    clinical.sort(key=lambda x: (-x[1], x[0]))
    best = [k for k, _ in clinical[:n_best]]

    logging.info("Thesis isolate selection:")
    logging.info("  ATCC (required): %s  (display=%s)", atcc_key, display.get(atcc_key, atcc_key))
    for i, k in enumerate(best, 1):
        logging.info(
            "  Best clinical #%d: %s  score=%.1f  (display=%s)",
            i, k, scores.get(k, 0), display.get(k, k),
        )
    return atcc_key, best, scores


def _thesis_groups_for_isolates(
    records: List[PlateRecord],
    iso_keys: List[str],
) -> Tuple[
    Dict[Tuple[str, str], Dict[str, PlateRecord]],
    Dict[Tuple[str, str], str],
]:
    """Build (iso_key, abx) → type_map and display names for selected isolates only."""
    key_set = {base_isolate_key(k) for k in iso_keys}
    # also accept direct matches
    key_set |= set(iso_keys)
    groups: Dict[Tuple[str, str], Dict[str, PlateRecord]] = defaultdict(dict)
    display_iso: Dict[Tuple[str, str], str] = {}
    for r in records:
        bk = base_isolate_key(r.isolate)
        if bk not in key_set and r.isolate not in key_set:
            # ATCC fuzzy
            if not (any(is_atcc_qc(k) for k in iso_keys) and is_atcc_qc(r.isolate)):
                continue
            if not is_atcc_qc(r.isolate):
                continue
            bk = next((k for k in iso_keys if is_atcc_qc(k)), bk)
        key = (bk, r.antibiotic)
        groups[key][r.image_type] = r
        prev = display_iso.get(key)
        if prev is None or len(r.isolate) < len(prev):
            display_iso[key] = r.isolate
    return groups, display_iso


def _add_thesis_intro_slide(
    prs: Presentation,
    atcc_key: str,
    best_keys: List[str],
    display_map: Dict[str, str],
    n_plate_slides: int,
):
    slide = blank_white_slide(prs)
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(1.15)
    )
    set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.4), Inches(0.25), Inches(12.5), Inches(0.55),
        "Thesis Summary – Selected Isolates Plate Gallery",
        font_size=28, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    add_text_box(
        slide, Inches(0.4), Inches(0.75), Inches(12.5), Inches(0.35),
        "Neisseria gonorrhoeae  •  ATCC 49226 QC  •  3 Best Clinical Isolates  •  8 Antibiotics",
        font_size=14, bold=False, color=RGBColor(0xD4, 0xE6, 0xF1), align=PP_ALIGN.LEFT,
    )

    body_y = 1.45
    add_text_box(
        slide, Inches(0.5), Inches(body_y), Inches(12.3), Inches(0.35),
        "Purpose", font_size=16, bold=True, color=RGBColor(0x1A, 0x52, 0x7A),
    )
    add_text_box(
        slide, Inches(0.5), Inches(body_y + 0.35), Inches(12.3), Inches(0.7),
        "Compact, thesis-ready gallery of the highest-quality plate images. "
        "ATCC 49226 is included as the mandatory QC reference. Three clinical isolates "
        "were selected by automated scoring for complete image sets (Raw + Circular), "
        "image clarity / strip-centering proxy, and MIC–McFarland–comparison data completeness.",
        font_size=14, color=RGBColor(0x2C, 0x3E, 0x50),
    )

    add_text_box(
        slide, Inches(0.5), Inches(body_y + 1.15), Inches(12.3), Inches(0.35),
        "Selected isolates", font_size=16, bold=True, color=RGBColor(0x1A, 0x52, 0x7A),
    )
    lines = [f"• QC reference:  {display_map.get(atcc_key, atcc_key)}  (ATCC 49226)"]
    for i, k in enumerate(best_keys, 1):
        lines.append(f"• Clinical #{i}:  {display_map.get(k, k)}")
    add_text_box(
        slide, Inches(0.5), Inches(body_y + 1.50), Inches(12.3), Inches(1.4),
        "\n".join(lines), font_size=14, color=RGBColor(0x2C, 0x3E, 0x50),
    )

    add_text_box(
        slide, Inches(0.5), Inches(body_y + 3.1), Inches(12.3), Inches(0.35),
        "Deck structure", font_size=16, bold=True, color=RGBColor(0x1A, 0x52, 0x7A),
    )
    add_text_box(
        slide, Inches(0.5), Inches(body_y + 3.45), Inches(12.3), Inches(1.2),
        "1. Introduction (this slide)\n"
        "2. Summary & comparison tables for selected isolates (≈4–5 slides)\n"
        f"3. ATCC 49226 – 8 antibiotics × 2 slides (Raw + Dual circular) = 16 slides\n"
        f"4. 3 best clinical isolates – 8 antibiotics × 2 slides each = 48 slides\n"
        f"Plate image slides in this deck: ~{n_plate_slides}  |  Style identical to master PPTX",
        font_size=14, color=RGBColor(0x2C, 0x3E, 0x50),
    )


def _add_thesis_summary_slides(
    prs: Presentation,
    atcc_key: str,
    best_keys: List[str],
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    display_map: Dict[str, str],
):
    """4–5 summary / comparison slides for the selected isolates only."""
    selected = [atcc_key] + list(best_keys)
    selected_disp = [display_map.get(k, k) for k in selected]
    comparison_index = build_comparison_index(comparison)

    # Collect per (iso, abx) info from records
    info: Dict[Tuple[str, str], PlateRecord] = {}
    for r in records:
        bk = base_isolate_key(r.isolate)
        if is_atcc_qc(r.isolate):
            bk = atcc_key
        if bk not in selected and not (is_atcc_qc(r.isolate) and atcc_key in selected):
            continue
        key = (bk, r.antibiotic)
        prev = info.get(key)
        if prev is None or r.image_type == IMAGE_TYPE_RAW_JPG:
            info[key] = r

    # --- Slide A: MIC overview matrix (selected isolates × 8 abx) ---
    slide = blank_white_slide(prs)
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.70)
    )
    set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.15), Inches(12.5), Inches(0.45),
        "Summary – Rounded E-strip MIC (µg/mL) for Selected Isolates",
        font_size=22, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    n_iso = len(selected)
    n_rows = 1 + n_iso
    n_cols = 1 + len(ANTIBIOTIC_ORDER)
    col_w = [Inches(1.8)] + [Inches(1.35)] * len(ANTIBIOTIC_ORDER)
    tbl = slide.shapes.add_table(
        n_rows, n_cols, Inches(0.35), Inches(1.0), sum(col_w, Inches(0)), Inches(0.42 * n_rows)
    ).table
    for ci, w in enumerate(col_w):
        tbl.columns[ci].width = w
    _style_cell(tbl.cell(0, 0), "Isolate", size=12, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x1A, 0x52, 0x7A))
    for ci, abx in enumerate(ANTIBIOTIC_ORDER):
        _style_cell(
            tbl.cell(0, ci + 1), ANTIBIOTIC_SHORT.get(abx, abx[:3]),
            size=12, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x1A, 0x52, 0x7A),
        )
    for ri, ik in enumerate(selected):
        _style_cell(
            tbl.cell(ri + 1, 0), selected_disp[ri],
            size=12, bold=True, color=RGBColor(0x2C, 0x3E, 0x50),
            fill=RGBColor(0xEF, 0xF5, 0xF9) if ri % 2 else RGBColor(255, 255, 255),
        )
        for ci, abx in enumerate(ANTIBIOTIC_ORDER):
            rec = info.get((ik, abx))
            mic = (rec.mic_value if rec and rec.mic_value else "—") or "—"
            cat = (rec.category if rec else "") or ""
            fill = RGBColor(0xEF, 0xF5, 0xF9) if ri % 2 else RGBColor(255, 255, 255)
            tc = CATEGORY_COLORS.get(cat, RGBColor(0x2C, 0x3E, 0x50)) if cat else RGBColor(0x2C, 0x3E, 0x50)
            _style_cell(tbl.cell(ri + 1, ci + 1), str(mic), size=12, bold=True, color=tc, fill=fill)

    # --- Slide B: Category overview ---
    slide = blank_white_slide(prs)
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.70)
    )
    set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.15), Inches(12.5), Inches(0.45),
        "Summary – Interpretive Category for Selected Isolates",
        font_size=22, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    tbl = slide.shapes.add_table(
        n_rows, n_cols, Inches(0.35), Inches(1.0), sum(col_w, Inches(0)), Inches(0.42 * n_rows)
    ).table
    for ci, w in enumerate(col_w):
        tbl.columns[ci].width = w
    _style_cell(tbl.cell(0, 0), "Isolate", size=12, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x1A, 0x52, 0x7A))
    for ci, abx in enumerate(ANTIBIOTIC_ORDER):
        _style_cell(
            tbl.cell(0, ci + 1), ANTIBIOTIC_SHORT.get(abx, abx[:3]),
            size=12, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x1A, 0x52, 0x7A),
        )
    for ri, ik in enumerate(selected):
        _style_cell(
            tbl.cell(ri + 1, 0), selected_disp[ri],
            size=12, bold=True, color=RGBColor(0x2C, 0x3E, 0x50),
            fill=RGBColor(0xEF, 0xF5, 0xF9) if ri % 2 else RGBColor(255, 255, 255),
        )
        for ci, abx in enumerate(ANTIBIOTIC_ORDER):
            rec = info.get((ik, abx))
            cat = (rec.category if rec and rec.category else "—") or "—"
            abbr = _cat_abbrev(cat) if cat != "—" else "—"
            fill = RGBColor(0xEF, 0xF5, 0xF9) if ri % 2 else RGBColor(255, 255, 255)
            tc = CATEGORY_COLORS.get(cat, RGBColor(0x2C, 0x3E, 0x50))
            _style_cell(tbl.cell(ri + 1, ci + 1), abbr, size=13, bold=True, color=tc, fill=fill)

    # --- Slide C: McFarland overview ---
    slide = blank_white_slide(prs)
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.70)
    )
    set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.15), Inches(12.5), Inches(0.45),
        "Summary – McFarland for Selected Isolates",
        font_size=22, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    tbl = slide.shapes.add_table(
        n_rows, n_cols, Inches(0.35), Inches(1.0), sum(col_w, Inches(0)), Inches(0.42 * n_rows)
    ).table
    for ci, w in enumerate(col_w):
        tbl.columns[ci].width = w
    _style_cell(tbl.cell(0, 0), "Isolate", size=12, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x1A, 0x52, 0x7A))
    for ci, abx in enumerate(ANTIBIOTIC_ORDER):
        _style_cell(
            tbl.cell(0, ci + 1), ANTIBIOTIC_SHORT.get(abx, abx[:3]),
            size=12, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x1A, 0x52, 0x7A),
        )
    for ri, ik in enumerate(selected):
        _style_cell(
            tbl.cell(ri + 1, 0), selected_disp[ri],
            size=12, bold=True, color=RGBColor(0x2C, 0x3E, 0x50),
            fill=RGBColor(0xEF, 0xF5, 0xF9) if ri % 2 else RGBColor(255, 255, 255),
        )
        for ci, abx in enumerate(ANTIBIOTIC_ORDER):
            rec = info.get((ik, abx))
            mcf = (rec.mcfarland if rec and rec.mcfarland else "—") or "—"
            fill = RGBColor(0xEF, 0xF5, 0xF9) if ri % 2 else RGBColor(255, 255, 255)
            _style_cell(tbl.cell(ri + 1, ci + 1), str(mcf), size=12, bold=True,
                        color=RGBColor(0x2C, 0x3E, 0x50), fill=fill)

    # --- Slide D: EST vs AD vs DD agreement for clinical best (compact) ---
    slide = blank_white_slide(prs)
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.70)
    )
    set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.15), Inches(12.5), Inches(0.45),
        "Summary – Method Agreement (EST vs AD / DD) for Selected Isolates",
        font_size=20, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    # One block per clinical isolate + ATCC
    y = 0.95
    for ik, disp in zip(selected, selected_disp):
        add_text_box(
            slide, Inches(0.35), Inches(y), Inches(12.5), Inches(0.28),
            disp, font_size=13, bold=True, color=RGBColor(0x1A, 0x52, 0x7A),
        )
        y += 0.28
        row_h = 0.32
        t = slide.shapes.add_table(2, 1 + len(ANTIBIOTIC_ORDER), Inches(0.35), Inches(y),
                                  Inches(12.6), Inches(row_h * 2)).table
        t.columns[0].width = Inches(1.5)
        for ci in range(len(ANTIBIOTIC_ORDER)):
            t.columns[ci + 1].width = Inches(1.39)
        _style_cell(t.cell(0, 0), "Abx→", size=10, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x2C, 0x3E, 0x50))
        for ci, abx in enumerate(ANTIBIOTIC_ORDER):
            _style_cell(
                t.cell(0, ci + 1), ANTIBIOTIC_SHORT.get(abx, abx[:3]),
                size=10, bold=True, color=RGBColor(255, 255, 255), fill=RGBColor(0x2C, 0x3E, 0x50),
            )
        _style_cell(t.cell(1, 0), "E/A · E/D", size=10, bold=True, color=RGBColor(0x2C, 0x3E, 0x50), fill=RGBColor(0xEF, 0xF5, 0xF9))
        for ci, abx in enumerate(ANTIBIOTIC_ORDER):
            # Build a temporary PlateRecord for lookup
            rec = info.get((ik, abx))
            if rec is None:
                val = "—"
                tc = RGBColor(0x7F, 0x8C, 0x8D)
            else:
                crow = get_comparison_row(rec, comparison_index)
                if crow is None:
                    ea = _pair_agree(rec.category, "")
                    val = "—"
                    tc = RGBColor(0x7F, 0x8C, 0x8D)
                else:
                    ea = _norm_vs_label(crow.est_vs_ad, _pair_agree(crow.est_cat, crow.ad_cat))
                    ed = _norm_vs_label(crow.est_vs_dd, _pair_agree(crow.est_cat, crow.dd_cat))
                    a_s = "✓" if ea == "Agree" else ("✗" if ea == "Not_Agree" else "—")
                    d_s = "✓" if ed == "Agree" else ("✗" if ed == "Not_Agree" else "—")
                    val = f"{a_s} · {d_s}"
                    if a_s == "✓" and d_s == "✓":
                        tc = RGBColor(0x1E, 0x84, 0x49)
                    elif "✗" in val:
                        tc = RGBColor(0xC0, 0x39, 0x2B)
                    else:
                        tc = RGBColor(0x7F, 0x8C, 0x8D)
            _style_cell(t.cell(1, ci + 1), val, size=11, bold=True, color=tc, fill=RGBColor(255, 255, 255))
        y += row_h * 2 + 0.18
        if y > 6.8:
            break

    # --- Slide E: Selection rationale ---
    slide = blank_white_slide(prs)
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.70)
    )
    set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
    header.line.fill.background()
    add_text_box(
        slide, Inches(0.35), Inches(0.15), Inches(12.5), Inches(0.45),
        "Selection Rationale – Why These Isolates for Thesis Figures",
        font_size=20, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    rationale = (
        "ATCC 49226 is the CLSI-recommended QC strain for N. gonorrhoeae antimicrobial testing and is "
        "mandatory in this summary deck so every thesis figure set includes a reference plate.\n\n"
        "The three clinical isolates were ranked by an automated composite score that prioritises:\n"
        "  (1) Full image-type coverage (Raw JPG + Circular white-BG + Transparent PNG) across the 8 antibiotics\n"
        "  (2) Image clarity proxy – high resolution, near-square circular crops (strip centered on plate),\n"
        "      and larger file size (less compression artefacts so colonies and E-strip scale remain readable)\n"
        "  (3) Complete MIC, McFarland, and multi-method comparison data (EST / AD / DD / WGS)\n\n"
        "Use the Raw slides for method-comparison panels and the Dual circular slides for clean thesis plates. "
        "All styling matches the master All-in-One PPTX so figures stay visually consistent."
    )
    add_text_box(
        slide, Inches(0.45), Inches(1.0), Inches(12.4), Inches(5.8),
        rationale, font_size=14, color=RGBColor(0x2C, 0x3E, 0x50),
    )


def _emit_isolate_abx_pair_slides(
    prs: Presentation,
    iso_key: str,
    abx: str,
    type_map: Dict[str, PlateRecord],
    display_iso: str,
    comparison_index: Dict[Tuple[str, str], ComparisonRow],
) -> Tuple[int, int]:
    """Emit Raw + Dual slides for one isolate×abx (same style as master). Returns (n_raw, n_dual)."""
    n_raw = n_dual = 0
    raw = type_map.get(IMAGE_TYPE_RAW_JPG)
    white = type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG)
    png = type_map.get(IMAGE_TYPE_CIRCULAR_PNG)
    info = raw or white or png
    if info is None:
        return 0, 0
    clean_iso = display_iso or info.isolate
    if info.isolate != clean_iso:
        info = PlateRecord(
            image_path=info.image_path, isolate=clean_iso, antibiotic=info.antibiotic,
            mic_value=info.mic_value, category=info.category, mcfarland=info.mcfarland,
            source_folder=info.source_folder, image_type=info.image_type,
        )
    if raw is not None:
        if raw.isolate != clean_iso:
            raw = PlateRecord(
                image_path=raw.image_path, isolate=clean_iso, antibiotic=raw.antibiotic,
                mic_value=raw.mic_value, category=raw.category, mcfarland=raw.mcfarland,
                source_folder=raw.source_folder, image_type=raw.image_type,
            )
        comp = get_comparison_row(raw, comparison_index)
        add_plate_slide(prs, raw, panel_side="right", comparison_row=comp, show_method_comparison=True)
        n_raw = 1
    if white is not None or png is not None:
        dual_info = info
        for cand in (white, png, raw):
            if cand is not None:
                dual_info = PlateRecord(
                    image_path=cand.image_path, isolate=clean_iso, antibiotic=cand.antibiotic,
                    mic_value=cand.mic_value or info.mic_value,
                    category=cand.category if cand.category != "Unknown" else info.category,
                    mcfarland=cand.mcfarland or info.mcfarland,
                    source_folder=cand.source_folder, image_type=cand.image_type,
                )
                break
        if white and white.isolate != clean_iso:
            white = PlateRecord(
                image_path=white.image_path, isolate=clean_iso, antibiotic=white.antibiotic,
                mic_value=white.mic_value, category=white.category, mcfarland=white.mcfarland,
                source_folder=white.source_folder, image_type=white.image_type,
            )
        if png and png.isolate != clean_iso:
            png = PlateRecord(
                image_path=png.image_path, isolate=clean_iso, antibiotic=png.antibiotic,
                mic_value=png.mic_value, category=png.category, mcfarland=png.mcfarland,
                source_folder=png.source_folder, image_type=png.image_type,
            )
        dual_comp = get_comparison_row(dual_info, comparison_index)
        add_dual_circular_slide(prs, white, png, dual_info, comparison_row=dual_comp)
        n_dual = 1
    return n_raw, n_dual


def build_thesis_summary_pptx(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
) -> Optional[Path]:
    """
    Short thesis deck:
      • Intro
      • 4–5 summary / comparison slides (selected isolates only)
      • ATCC49226 × 8 abx × 2 slides = 16
      • 3 best clinical × 8 abx × 2 slides = 48
      Total plate-image slides ≈ 64; style identical to master PPTX.
    """
    atcc_key, best_keys, scores = select_thesis_isolates(records, comparison, n_best=3)
    selected = [atcc_key] + best_keys
    groups, display_iso = _thesis_groups_for_isolates(records, selected)

    # Display names for intro
    disp_map: Dict[str, str] = {}
    for (ik, abx), name in display_iso.items():
        if ik not in disp_map or len(name) < len(disp_map[ik]):
            disp_map[ik] = strip_junk_suffixes(name) or name
    for k in selected:
        if k not in disp_map:
            disp_map[k] = k

    n_expected = 0
    for ik in selected:
        for abx in ANTIBIOTIC_ORDER:
            if (ik, abx) in groups or any(
                base_isolate_key(k) == ik and a == abx for (k, a) in groups
            ):
                n_expected += 2  # raw + dual target

    if dry_run:
        logging.info("DRY-RUN – would create thesis summary PPTX %s", output_path.name)
        logging.info("  ATCC: %s | Best: %s | ~%d plate slides", atcc_key, best_keys, n_expected)
        return output_path

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    comparison_index = build_comparison_index(comparison)

    _add_thesis_intro_slide(prs, atcc_key, best_keys, disp_map, n_expected)
    add_breakpoints_slide(prs)
    _add_thesis_summary_slides(prs, atcc_key, best_keys, records, comparison, disp_map)

    n_raw = n_dual = 0

    # --- ATCC section (16 slides target) ---
    add_section_slide(prs, "ATCC 49226 QC – All 8 Antibiotics", 8, image_type="")
    for abx in ANTIBIOTIC_ORDER:
        # find type_map for this ATCC × abx
        type_map = groups.get((atcc_key, abx))
        if not type_map:
            for (ik, a), tm in groups.items():
                if a == abx and is_atcc_qc(ik):
                    type_map = tm
                    break
        if not type_map:
            logging.info("  · Thesis ATCC missing images for %s", abx)
            continue
        dname = display_iso.get((atcc_key, abx)) or disp_map.get(atcc_key, atcc_key)
        r, d = _emit_isolate_abx_pair_slides(prs, atcc_key, abx, type_map, dname, comparison_index)
        n_raw += r
        n_dual += d

    # --- 3 best clinical (48 slides target) ---
    for rank, ik in enumerate(best_keys, 1):
        add_section_slide(
            prs,
            f"Clinical isolate #{rank}: {disp_map.get(ik, ik)} – All 8 Antibiotics",
            8,
            image_type="",
        )
        for abx in ANTIBIOTIC_ORDER:
            type_map = groups.get((ik, abx))
            if not type_map:
                for (k, a), tm in groups.items():
                    if a == abx and base_isolate_key(k) == base_isolate_key(ik):
                        type_map = tm
                        break
            if not type_map:
                logging.info("  · Thesis best #%d (%s) missing images for %s", rank, ik, abx)
                continue
            dname = display_iso.get((ik, abx)) or disp_map.get(ik, ik)
            r, d = _emit_isolate_abx_pair_slides(prs, ik, abx, type_map, dname, comparison_index)
            n_raw += r
            n_dual += d

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    _cleanup_pptx_temp_files()  # only after successful save
    logging.info(
        "Thesis summary PPTX → %s  (raw=%d dual=%d total_slides=%d)",
        output_path, n_raw, n_dual, len(prs.slides),
    )
    return output_path
