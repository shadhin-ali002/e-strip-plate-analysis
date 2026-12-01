"""Editable infographic decks."""
from __future__ import annotations

import logging
import re
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image as PILImage
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from ng_estrip.core.constants import (
    ANTIBIOTIC_ORDER,
    ANTIBIOTIC_SHORT,
    IMAGE_TYPE_CIRCULAR_PNG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
    IMAGE_TYPE_RAW_JPG,
    INFOGRAPHIC_ROOT_NAME,
    INFOGRAPHIC_STYLE2_FOLDER,
    INFOGRAPHIC_STYLE2_PPTX_NAME,
    INFOGRAPHIC_STYLE3_FOLDER,
    INFOGRAPHIC_STYLE3_PPTX_NAME,
)
from ng_estrip.core.ids import (
    natural_isolate_sort_key,
)
from ng_estrip.core.records import (
    ComparisonRow,
    PlateRecord,
    _group_records_by_iso_abx,
    build_comparison_index,
    get_comparison_row,
)
from ng_estrip.galleries.pptx_common import (
    _PPTX_TEMP_FILES,
    _add_rounded_rect,
    _cleanup_pptx_temp_files,
    _hex_to_rgb,
    _style_table_cell,
    add_text_box,
    set_shape_fill,
)
from ng_estrip.galleries.pptx_slides import (
    add_breakpoints_slide,
)
from ng_estrip.imaging.infographic import (
    _PANEL_STYLES,
    HAS_MATPLOTLIB,
    build_panel_data_from_record,
    build_radial_panel,
)
from ng_estrip.io.photo_index import (
    strip_junk_suffixes,
)


def _add_leader_line(slide, x1, y1, x2, y2, color: RGBColor, width_pt: float = 1.75):
    """Straight connector from (x1,y1) to (x2,y2) in inches — plate-to-card leader (style)."""
    try:
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            Inches(x1), Inches(y1), Inches(x2), Inches(y2),
        )
        conn.line.color.rgb = color
        conn.line.width = Pt(width_pt)
        return conn
    except Exception:
        # Fallback: thin rectangle approximating a short horizontal/vertical segment
        return None


def add_style_editable_slide(
    prs: Presentation,
    data: dict,
    photo_path: Path,
    style: str = "style2",
) -> None:
    """
    Fully editable Style2 / Style3 slide:
      • header bar + category badge
      • circular plate photo (center)
      • left cards: MIC (value only), McFarland, Population
      • right cards: Isolate ID, Collection time/site, Specimen  (equal gaps)
      • -style connecting leader lines from plate to each info card
      • 2 real PowerPoint tables at bottom
      • NO E-TEST strip caption
    """
    S = _PANEL_STYLES[style]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # background
    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height
    )
    set_shape_fill(bg, _hex_to_rgb(S["bg1"]))
    bg.line.fill.background()

    # ---- header ----
    head = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.18), Inches(0.12), Inches(12.97), Inches(0.78)
    )
    set_shape_fill(head, _hex_to_rgb(S["head1"]))
    head.line.fill.background()
    try:
        head.adjustments[0] = 0.15
    except Exception:
        pass
    add_text_box(
        slide, Inches(0.55), Inches(0.18), Inches(9.0), Inches(0.42),
        data["drug"], font_size=26, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
    )
    add_text_box(
        slide, Inches(0.55), Inches(0.55), Inches(9.0), Inches(0.28),
        f"Isolate {data['isolate']}  |  {data['subtitle']}",
        font_size=12, bold=False, color=_hex_to_rgb(S["subtitle"]), align=PP_ALIGN.LEFT,
    )
    # category badge (header only)
    _add_rounded_rect(slide, 10.55, 0.22, 2.35, 0.55, _hex_to_rgb(S["green"]))
    add_text_box(
        slide, Inches(10.55), Inches(0.28), Inches(2.35), Inches(0.45),
        data["category"], font_size=14, bold=True, color=RGBColor(255, 255, 255),
        align=PP_ALIGN.CENTER,
    )

    # ---- layout band for cards + plate ----
    # Left / right cards share equal vertical gaps
    card_w = 3.55
    lx, rx = 0.22, 9.55
    band_top, band_bot = 1.05, 4.55
    gap = 0.12
    # Left: MIC taller, then 2 small
    h_hero = 1.35
    h_sm = (band_bot - band_top - h_hero - 2 * gap) / 2  # equal remainder
    left_specs = [
        (band_top, h_hero, f"MIC ({data['mic_unit']})", data["mic"], True),
        (band_top + h_hero + gap, h_sm, "McFarland standard", data["mcfarland"], False),
        (band_bot - h_sm, h_sm, "Population", data["population"], False),
    ]
    # Right: 4 equal cards with same gap as left small cards
    h_r = h_sm
    need = 4 * h_r + 3 * gap
    band_h = band_bot - band_top
    if need > band_h:
        h_r = (band_h - 3 * gap) / 4
    right_specs = [
        ("Isolate ID", data["isolate"]),
        ("Collection time", data["coll_time"]),
        ("Collection site", data["coll_site"]),
        ("Specimen type", data["specimen"]),
    ]

    def _card(x, y, w, h, label, value, hero=False):
        fill = _hex_to_rgb(S["hero1"] if hero else S["card"])
        edge = _hex_to_rgb(S["card_edge"])
        _add_rounded_rect(slide, x, y, w, h, fill, edge if not hero else None)
        lab_c = RGBColor(255, 255, 255) if hero else _hex_to_rgb(S["label"])
        val_c = RGBColor(255, 255, 255) if hero else _hex_to_rgb(S["value"])
        add_text_box(
            slide, Inches(x + 0.18), Inches(y + 0.08), Inches(w - 0.30), Inches(0.28),
            label, font_size=11, bold=True, color=lab_c, align=PP_ALIGN.LEFT,
        )
        # MIC value only — no category chip inside card
        vsize = 28 if hero else 16
        add_text_box(
            slide, Inches(x + 0.18), Inches(y + (0.42 if hero else 0.32)),
            Inches(w - 0.30), Inches(0.55 if hero else 0.36),
            str(value), font_size=vsize, bold=True, color=val_c, align=PP_ALIGN.LEFT,
        )

    for y, h, lab, val, hero in left_specs:
        _card(lx, y, card_w, h, lab, val, hero=hero)
    for i, (lab, val) in enumerate(right_specs):
        y = band_top + i * (h_r + gap)
        _card(rx, y, card_w, h_r, lab, val, hero=False)

    # ---- center plate photo ----
    plate_size = 3.55
    px = (13.333 - plate_size) / 2
    py = band_top + (band_bot - band_top - plate_size) / 2
    try:
        img = PILImage.open(photo_path)
        # square crop for circular feel
        w, h = img.size
        s = min(w, h)
        img = img.crop(((w - s) // 2, (h - s) // 2, (w + s) // 2, (h + s) // 2))
        tmp = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
        img.save(tmp.name, format="PNG")
        tmp.close()
        _PPTX_TEMP_FILES.append(tmp.name)
        # soft ring behind
        ring = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(px - 0.08), Inches(py - 0.08),
            Inches(plate_size + 0.16), Inches(plate_size + 0.16),
        )
        set_shape_fill(ring, _hex_to_rgb(S["ring"]))
        ring.line.fill.background()
        slide.shapes.add_picture(
            tmp.name, Inches(px), Inches(py), Inches(plate_size), Inches(plate_size)
        )
    except Exception as e:
        logging.warning("Style editable plate image fail: %s", e)

    # ---- -style connecting leader lines: plate center → each info card ----
    # Matches matplotlib _panel_leader geometry used in build_radial_panel / .
    cx = px + plate_size / 2.0
    cy = py + plate_size / 2.0
    r_edge = plate_size / 2.0 * 1.02  # just outside plate ring
    leader_col = _hex_to_rgb(S.get("leader", S.get("ring", "#79A9D6")))
    # Left cards: line ends at right edge of left card (lx + card_w)
    for y, h, lab, val, hero in left_specs:
        card_mid_y = y + h / 2.0
        card_x = lx + card_w
        dx, dy = card_x - cx, card_mid_y - cy
        dist = (dx * dx + dy * dy) ** 0.5 or 1.0
        sx = cx + dx / dist * r_edge
        sy = cy + dy / dist * r_edge
        _add_leader_line(slide, sx, sy, card_x, card_mid_y, leader_col, width_pt=1.75)
        # endpoint dots (small ovals) like _panel_leader
        try:
            d = 0.08
            o1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx - d / 2), Inches(sy - d / 2), Inches(d), Inches(d))
            set_shape_fill(o1, _hex_to_rgb(S["ring"]))
            o1.line.fill.background()
            o2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(card_x - d / 2), Inches(card_mid_y - d / 2), Inches(d), Inches(d))
            set_shape_fill(o2, leader_col)
            o2.line.fill.background()
        except Exception:
            pass
    # Right cards: line ends at left edge of right card (rx)
    for i, (lab, val) in enumerate(right_specs):
        y = band_top + i * (h_r + gap)
        card_mid_y = y + h_r / 2.0
        card_x = rx
        dx, dy = card_x - cx, card_mid_y - cy
        dist = (dx * dx + dy * dy) ** 0.5 or 1.0
        sx = cx + dx / dist * r_edge
        sy = cy + dy / dist * r_edge
        _add_leader_line(slide, sx, sy, card_x, card_mid_y, leader_col, width_pt=1.75)
        try:
            d = 0.08
            o1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx - d / 2), Inches(sy - d / 2), Inches(d), Inches(d))
            set_shape_fill(o1, _hex_to_rgb(S["ring"]))
            o1.line.fill.background()
            o2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(card_x - d / 2), Inches(card_mid_y - d / 2), Inches(d), Inches(d))
            set_shape_fill(o2, leader_col)
            o2.line.fill.background()
        except Exception:
            pass

    # ---- bottom tables (REAL PowerPoint tables) ----
    tbl_y = 4.75
    tbl_h = 2.45
    tw = 6.25
    gap_t = 0.30

    # METHOD_INTERPRETATION
    methods = data.get("methods") or []
    nrows = 1 + max(4, len(methods))
    t1 = slide.shapes.add_table(nrows, 3, Inches(0.22), Inches(tbl_y), Inches(tw), Inches(tbl_h)).table
    t1.columns[0].width = Inches(1.6)
    t1.columns[1].width = Inches(2.2)
    t1.columns[2].width = Inches(2.45)
    hdr_fill = _hex_to_rgb(S["tbl1"])
    alt = _hex_to_rgb(S["row_b"])
    white = _hex_to_rgb(S["row_a"])
    val_c = _hex_to_rgb(S["value"])
    green = _hex_to_rgb(S["green"])
    red = RGBColor(0xE0, 0x48, 0x3C)
    _style_table_cell(t1.cell(0, 0), "Method", size=12, bold=True, color=RGBColor(255, 255, 255), fill=hdr_fill)
    _style_table_cell(t1.cell(0, 1), f"MIC ({data.get('mic_unit', 'µg/mL')})", size=12, bold=True, color=RGBColor(255, 255, 255), fill=hdr_fill)
    _style_table_cell(t1.cell(0, 2), "Category", size=12, bold=True, color=RGBColor(255, 255, 255), fill=hdr_fill)
    for i in range(4):
        m = methods[i] if i < len(methods) else ("—", "—", "—")
        row_fill = white if i % 2 == 0 else alt
        cat = m[2]
        cat_col = green if str(cat).lower().startswith(("sens", "in range")) else (
            red if str(cat).lower().startswith(("res", "nonsus", "out")) else val_c
        )
        _style_table_cell(t1.cell(i + 1, 0), m[0], size=12, bold=True, color=val_c, fill=row_fill)
        _style_table_cell(t1.cell(i + 1, 1), m[1], size=12, bold=True, color=val_c, fill=row_fill)
        _style_table_cell(t1.cell(i + 1, 2), cat, size=12, bold=True, color=cat_col, fill=row_fill)

    # METHOD AGREEMENT MATRIX
    labels = [m[0] for m in methods] or ["EST", "AD", "DD", "WGS"]
    n = len(labels)
    t2 = slide.shapes.add_table(
        n + 1, n + 1, Inches(0.22 + tw + gap_t), Inches(tbl_y), Inches(tw), Inches(tbl_h)
    ).table
    col_w = int(Inches(tw) / (n + 1))
    for c in range(n + 1):
        t2.columns[c].width = col_w
    _style_table_cell(t2.cell(0, 0), "", size=11, bold=True, color=RGBColor(255, 255, 255), fill=hdr_fill)
    for j, lab in enumerate(labels):
        _style_table_cell(t2.cell(0, j + 1), lab, size=11, bold=True, color=RGBColor(255, 255, 255), fill=hdr_fill)
        _style_table_cell(t2.cell(j + 1, 0), lab, size=11, bold=True, color=val_c, fill=white if j % 2 == 0 else alt)
    agree = data.get("agree_pairs") or set()
    hit_bg = _hex_to_rgb(S["hit_bg"])
    hit_txt = _hex_to_rgb(S["hit_txt"])
    for i, r_ in enumerate(labels):
        for j, c_ in enumerate(labels):
            row_fill = white if i % 2 == 0 else alt
            if (r_, c_) in agree:
                _style_table_cell(t2.cell(i + 1, j + 1), "✓", size=12, bold=True, color=hit_txt, fill=hit_bg)
            else:
                _style_table_cell(t2.cell(i + 1, j + 1), "—", size=11, bold=True, color=val_c, fill=row_fill)

    # agreement pill (optional label above matrix)
    if agree:
        pair = sorted({tuple(sorted(p)) for p in agree})[0]
        pill_txt = f"{pair[0]} ↔ {pair[1]}"
        _add_rounded_rect(slide, 10.55, 4.78, 2.35, 0.32, _hex_to_rgb(S["green"]))
        add_text_box(
            slide, Inches(10.55), Inches(4.78), Inches(2.35), Inches(0.32),
            pill_txt, font_size=11, bold=True, color=RGBColor(255, 255, 255),
            align=PP_ALIGN.CENTER,
        )


def _pick_circular_photo(type_map: Dict[str, PlateRecord]) -> Optional[PlateRecord]:
    """Prefer transparent PNG, then white-bg circular JPG."""
    return type_map.get(IMAGE_TYPE_CIRCULAR_PNG) or type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG)


def build_ng_mic_info_labeled(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_dir: Path,
    dry_run: bool = False,
) -> Dict[str, Optional[Path]]:
    """
    Build NG_MIC_Info_Labeled /
      Style2_CleanModern_PNG/   ← PNG previews (no strip, MIC value only)
      Style3_DarkTheme_PNG/
      NG_MIC_Info_Labeled_Style2_CleanModern.pptx  ← FULLY EDITABLE
      NG_MIC_Info_Labeled_Style3_DarkTheme.pptx    ← FULLY EDITABLE

    Uses circular plate images only. Dual/raw/master slide builders unchanged.
    """
    output_dir = Path(output_dir)
    root = output_dir / INFOGRAPHIC_ROOT_NAME
    dir2 = root / INFOGRAPHIC_STYLE2_FOLDER
    dir3 = root / INFOGRAPHIC_STYLE3_FOLDER
    pptx2 = root / f"{INFOGRAPHIC_STYLE2_PPTX_NAME}.pptx"
    pptx3 = root / f"{INFOGRAPHIC_STYLE3_PPTX_NAME}.pptx"

    groups, display_iso = _group_records_by_iso_abx(records)
    comparison_index = build_comparison_index(comparison)

    items: List[Tuple[str, str, PlateRecord, dict]] = []
    for (iso_key, abx), type_map in groups.items():
        circ = _pick_circular_photo(type_map)
        if circ is None:
            continue
        clean = display_iso.get((iso_key, abx), circ.isolate)
        clean = strip_junk_suffixes(clean) or clean
        info = circ
        for cand in (
            type_map.get(IMAGE_TYPE_RAW_JPG),
            type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG),
            type_map.get(IMAGE_TYPE_CIRCULAR_PNG),
        ):
            if cand is None:
                continue
            if (not info.mic_value or info.mic_value in {"", "—"}) and cand.mic_value:
                info = cand
                break
        crow = get_comparison_row(info, comparison_index)
        data = build_panel_data_from_record(info, crow)
        data["isolate"] = clean
        items.append((iso_key, abx, circ, data))

    items.sort(
        key=lambda t: (
            ANTIBIOTIC_ORDER.index(t[1]) if t[1] in ANTIBIOTIC_ORDER else 99,
            natural_isolate_sort_key(t[0]),
        )
    )

    logging.info(
        "NG_MIC_Info_Labeled (editable Style2/3): %d isolate×abx circular pairs → %s",
        len(items), root,
    )
    if dry_run:
        logging.info("DRY-RUN – would write Style2/Style3 PNGs + editable PPTX under %s", root)
        return {"root": root, "pptx2": pptx2, "pptx3": pptx3}

    if not items:
        logging.warning("No circular plate images – skip NG_MIC_Info_Labeled")
        return {"root": root, "pptx2": None, "pptx3": None}

    dir2.mkdir(parents=True, exist_ok=True)
    dir3.mkdir(parents=True, exist_ok=True)

    prs2 = Presentation()
    prs2.slide_width = Inches(13.333)
    prs2.slide_height = Inches(7.5)
    prs3 = Presentation()
    prs3.slide_width = Inches(13.333)
    prs3.slide_height = Inches(7.5)

    # title slides + breakpoints reference
    for prs, title, fill in (
        (prs2, "NG MIC Info – Style 2 Clean Modern (Editable)", RGBColor(0x0A, 0x4F, 0xA8)),
        (prs3, "NG MIC Info – Style 3 Dark Theme (Editable)", RGBColor(0x0A, 0x20, 0x36)),
    ):
        s0 = prs.slides.add_slide(prs.slide_layouts[6])
        bg = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
        set_shape_fill(bg, fill)
        bg.line.fill.background()
        add_text_box(
            s0, Inches(0.5), Inches(3.0), Inches(12.3), Inches(1.0),
            title, font_size=26, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.CENTER,
        )
        add_breakpoints_slide(prs)

    n_ok = 0
    for iso_key, abx, circ, data in items:
        short = ANTIBIOTIC_SHORT.get(abx, abx[:3].upper())
        safe_iso = re.sub(r"[^\w.\-]+", "_", data["isolate"])
        base_name = f"{safe_iso}_{short}"
        try:
            if HAS_MATPLOTLIB:
                p2 = dir2 / f"{base_name}_Style2_CleanModern.png"
                p3 = dir3 / f"{base_name}_Style3_DarkTheme.png"
                try:
                    build_radial_panel(circ.image_path, "style2", data, p2, dpi=140)
                    build_radial_panel(circ.image_path, "style3", data, p3, dpi=140)
                except Exception as e:
                    logging.warning("  PNG preview fail %s × %s: %s", data["isolate"], abx, e)
            # Fully editable PPTX slides
            add_style_editable_slide(prs2, data, circ.image_path, style="style2")
            add_style_editable_slide(prs3, data, circ.image_path, style="style3")
            n_ok += 1
            if n_ok % 15 == 0:
                logging.info("  … %d / %d editable Style2/3 slides", n_ok, len(items))
        except Exception as e:
            logging.warning("  Style2/3 fail %s × %s: %s", data["isolate"], abx, e)

    root.mkdir(parents=True, exist_ok=True)
    prs2.save(str(pptx2))
    prs3.save(str(pptx3))
    _cleanup_pptx_temp_files()
    logging.info(
        "NG_MIC_Info_Labeled done: %d pairs | PNGs → %s + %s | EDITABLE PPTX → %s + %s",
        n_ok, dir2.name, dir3.name, pptx2.name, pptx3.name,
    )
    return {"root": root, "pptx2": pptx2, "pptx3": pptx3, "n": n_ok}
