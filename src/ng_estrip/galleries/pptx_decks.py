"""Master, per-isolate, raw, dual and circular decks."""
from __future__ import annotations

import logging
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from ng_estrip.core.constants import (
    ANTIBIOTIC_ORDER,
    ANTIBIOTIC_SHORT,
    CATEGORY_COLORS,
    IMAGE_TYPE_CIRCULAR_PNG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
    IMAGE_TYPE_ORDER,
    IMAGE_TYPE_RAW_JPG,
    IMAGE_TYPE_TITLES,
)
from ng_estrip.core.ids import (
    base_isolate_key,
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
    _cleanup_pptx_temp_files,
    _prepare_image_for_pptx,
    add_text_box,
    blank_white_slide,
    set_shape_fill,
)
from ng_estrip.galleries.pptx_slides import (
    add_breakpoints_slide,
    add_comparison_table_slide,
    add_deck_title_slide,
    add_dual_circular_slide,
    add_mic_table_slide,
    add_plate_slide,
    add_section_slide,
    add_title_slide,
)
from ng_estrip.io.photo_index import (
    find_circular_siblings,
    strip_junk_suffixes,
)


def build_master_pptx(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
):

    if not records:
        logging.warning("No images to process for master PPTX")
        return

    type_counts = {t: sum(1 for r in records if r.image_type == t) for t in IMAGE_TYPE_ORDER}
    abx_set = {r.antibiotic for r in records}

    # Group by (base isolate, antibiotic) → {image_type: PlateRecord}
    groups: Dict[Tuple[str, str], Dict[str, PlateRecord]] = defaultdict(dict)
    display_iso: Dict[Tuple[str, str], str] = {}
    for r in records:
        key = (base_isolate_key(r.isolate), r.antibiotic)
        # prefer cleaner / shorter isolate display name
        prev = display_iso.get(key)
        if prev is None or len(r.isolate) < len(prev):
            display_iso[key] = r.isolate
        groups[key][r.image_type] = r

    n_pairs = len(groups)
    if dry_run:
        logging.info("DRY-RUN – would create %s with:", output_path.name)
        for t in IMAGE_TYPE_ORDER:
            logging.info("  %s  (%d images)", IMAGE_TYPE_TITLES[t], type_counts[t])
        logging.info("  Unique isolate x antibiotic pairs: %d  → ~%d plate slides", n_pairs, n_pairs * 2)
        logging.info("  Total images: %d  |  antibiotics: %d", len(records), len(abx_set))
        return

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    comparison_index = build_comparison_index(comparison)
    add_title_slide(prs, len(records), len(abx_set), type_counts)
    add_breakpoints_slide(prs)

    # Organise pairs by antibiotic for section slides
    by_abx: Dict[str, List[Tuple[str, Dict[str, PlateRecord]]]] = defaultdict(list)
    for (iso_key, abx), type_map in groups.items():
        by_abx[abx].append((iso_key, type_map))

    ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in by_abx]
    ordered_abx += sorted(a for a in by_abx if a not in ANTIBIOTIC_ORDER)

    n_raw_slides = 0
    n_dual_slides = 0
    n_dual_missing = 0

    for abx in ordered_abx:
        pairs = sorted(by_abx[abx], key=lambda it: natural_isolate_sort_key(it[0]))
        add_section_slide(prs, abx, len(pairs), image_type="")

        # MIC table from any available record per isolate
        table_recs = []
        for iso_key, type_map in pairs:
            rec = (
                type_map.get(IMAGE_TYPE_RAW_JPG)
                or type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG)
                or type_map.get(IMAGE_TYPE_CIRCULAR_PNG)
            )
            if rec:
                # ensure display isolate is clean
                rec = PlateRecord(
                    image_path=rec.image_path,
                    isolate=display_iso.get((iso_key, abx), rec.isolate),
                    antibiotic=rec.antibiotic,
                    mic_value=rec.mic_value,
                    category=rec.category,
                    mcfarland=rec.mcfarland,
                    source_folder=rec.source_folder,
                    image_type=rec.image_type,
                )
                table_recs.append(rec)
        if table_recs:
            add_mic_table_slide(prs, abx, table_recs)
        if abx in comparison and comparison[abx]:
            add_comparison_table_slide(prs, abx, comparison[abx])

        for iso_key, type_map in pairs:
            raw = type_map.get(IMAGE_TYPE_RAW_JPG)
            white = type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG)
            png = type_map.get(IMAGE_TYPE_CIRCULAR_PNG)
            info = raw or white or png
            if info is None:
                continue
            # normalize display isolate on the fly
            clean_iso = display_iso.get((iso_key, abx), info.isolate)
            if info.isolate != clean_iso:
                info = PlateRecord(
                    image_path=info.image_path,
                    isolate=clean_iso,
                    antibiotic=info.antibiotic,
                    mic_value=info.mic_value,
                    category=info.category,
                    mcfarland=info.mcfarland,
                    source_folder=info.source_folder,
                    image_type=info.image_type,
                )

            # --- Slide 1: Raw + method comparison ---
            if raw is not None:
                if raw.isolate != clean_iso:
                    raw = PlateRecord(
                        image_path=raw.image_path,
                        isolate=clean_iso,
                        antibiotic=raw.antibiotic,
                        mic_value=raw.mic_value or info.mic_value,
                        category=raw.category if raw.category != "Unknown" else info.category,
                        mcfarland=raw.mcfarland or info.mcfarland,
                        source_folder=raw.source_folder,
                        image_type=raw.image_type,
                    )
                comp_row = get_comparison_row(raw, comparison_index)
                add_plate_slide(
                    prs, raw, panel_side="right",
                    comparison_row=comp_row,
                    show_method_comparison=True,
                )
                n_raw_slides += 1
                logging.info(
                    "  + [Raw+cmp] %s | %s | McF=%s | MIC=%s | %s",
                    clean_iso, abx, raw.mcfarland or "—", raw.mic_value or "—", raw.category,
                )
            else:
                logging.info("  · [Raw missing] %s | %s – skipped raw slide", clean_iso, abx)

            # --- Slide 2: Dual circular (WhiteBG + PNG) ---
            # Prefer typed records; if missing, resolve *_circ.jpg / *_circ.png siblings
            # from any available image path for this isolate×abx (robust against
            # mis-classification in mixed All_in_One folders).
            seed = raw or white or png
            if seed is not None:
                sib_white, sib_png = find_circular_siblings(seed.image_path)
                if white is None and sib_white is not None:
                    white = PlateRecord(
                        image_path=sib_white,
                        isolate=clean_iso,
                        antibiotic=abx,
                        mic_value=info.mic_value,
                        category=info.category,
                        mcfarland=info.mcfarland,
                        source_folder=seed.source_folder,
                        image_type=IMAGE_TYPE_CIRCULAR_WHITE_JPG,
                    )
                if png is None and sib_png is not None:
                    png = PlateRecord(
                        image_path=sib_png,
                        isolate=clean_iso,
                        antibiotic=abx,
                        mic_value=info.mic_value,
                        category=info.category,
                        mcfarland=info.mcfarland,
                        source_folder=seed.source_folder,
                        image_type=IMAGE_TYPE_CIRCULAR_PNG,
                    )

            if white is not None or png is not None:
                dual_info = info
                for cand in (white, png, raw):
                    if cand and (cand.mic_value or cand.mcfarland):
                        dual_info = PlateRecord(
                            image_path=cand.image_path,
                            isolate=clean_iso,
                            antibiotic=cand.antibiotic,
                            mic_value=cand.mic_value or info.mic_value,
                            category=cand.category if cand.category != "Unknown" else info.category,
                            mcfarland=cand.mcfarland or info.mcfarland,
                            source_folder=cand.source_folder,
                            image_type=cand.image_type,
                        )
                        break
                else:
                    dual_info = PlateRecord(
                        image_path=info.image_path,
                        isolate=clean_iso,
                        antibiotic=info.antibiotic,
                        mic_value=info.mic_value,
                        category=info.category,
                        mcfarland=info.mcfarland,
                        source_folder=info.source_folder,
                        image_type=info.image_type,
                    )
                if white and white.isolate != clean_iso:
                    white = PlateRecord(
                        image_path=white.image_path, isolate=clean_iso,
                        antibiotic=white.antibiotic, mic_value=white.mic_value,
                        category=white.category, mcfarland=white.mcfarland,
                        source_folder=white.source_folder, image_type=white.image_type,
                    )
                if png and png.isolate != clean_iso:
                    png = PlateRecord(
                        image_path=png.image_path, isolate=clean_iso,
                        antibiotic=png.antibiotic, mic_value=png.mic_value,
                        category=png.category, mcfarland=png.mcfarland,
                        source_folder=png.source_folder, image_type=png.image_type,
                    )
                dual_comp = get_comparison_row(dual_info, comparison_index)
                add_dual_circular_slide(prs, white, png, dual_info, comparison_row=dual_comp)
                n_dual_slides += 1
                logging.info(
                    "  + [Dual circ] %s | %s | white=%s png=%s | McF=%s | MIC=%s | %s",
                    clean_iso, abx,
                    "yes" if white else "no",
                    "yes" if png else "no",
                    dual_info.mcfarland or "—",
                    dual_info.mic_value or "—",
                    dual_info.category,
                )
            else:
                logging.info("  · [Circular missing] %s | %s – no _circ.jpg/_circ.png siblings", clean_iso, abx)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    _cleanup_pptx_temp_files()  # only after successful save
    logging.info("Saved master PPTX → %s  (%d slides)", output_path, len(prs.slides))
    logging.info(
        "Plate slides: Raw+cmp=%d  Dual circular=%d  Dual skipped=%d",
        n_raw_slides, n_dual_slides, n_dual_missing,
    )


def build_raw_only_pptx(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
) -> Optional[Path]:
    """
    PPTX containing ONLY raw-image slides (with method-comparison panel +
    horizontal Basic_Info). Same slide style as the master deck raw slides.
    Includes title + per-antibiotic section dividers.
    """
    if not records:
        logging.warning("No images for raw-only PPTX")
        return None

    groups, display_iso = _group_records_by_iso_abx(records)
    by_abx: Dict[str, List[Tuple[str, Dict[str, PlateRecord]]]] = defaultdict(list)
    for (iso_key, abx), type_map in groups.items():
        if IMAGE_TYPE_RAW_JPG in type_map:
            by_abx[abx].append((iso_key, type_map))

    ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in by_abx]
    ordered_abx += sorted(a for a in by_abx if a not in ANTIBIOTIC_ORDER)
    n_raw_pairs = sum(len(v) for v in by_abx.values())

    if dry_run:
        logging.info("DRY-RUN – would create raw-only PPTX %s  (~%d raw slides)",
                     output_path.name, n_raw_pairs)
        return output_path

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    comparison_index = build_comparison_index(comparison)

    n_raw_imgs = sum(1 for r in records if r.image_type == IMAGE_TYPE_RAW_JPG)
    add_deck_title_slide(
        prs,
        "MIC Info – Raw Cropped & Aligned Plates Only",
        "Neisseria gonorrhoeae  •  E-strip MIC  •  method comparison panel",
        [
            f"{n_raw_imgs} raw plate images  •  {len(ordered_abx)} antibiotics",
            "Each slide: raw JPG + EST/DD/AD/WGS panel + Basic_Info strip",
        ],
    )
    add_breakpoints_slide(prs)

    n_raw = 0
    for abx in ordered_abx:
        pairs = sorted(by_abx[abx], key=lambda it: natural_isolate_sort_key(it[0]))
        add_section_slide(prs, f"{abx}  –  Raw images only", len(pairs), image_type=IMAGE_TYPE_RAW_JPG)

        for iso_key, type_map in pairs:
            raw = type_map.get(IMAGE_TYPE_RAW_JPG)
            if raw is None:
                continue
            clean_iso = display_iso.get((iso_key, abx), raw.isolate)
            if raw.isolate != clean_iso:
                raw = PlateRecord(
                    image_path=raw.image_path, isolate=clean_iso, antibiotic=raw.antibiotic,
                    mic_value=raw.mic_value, category=raw.category, mcfarland=raw.mcfarland,
                    source_folder=raw.source_folder, image_type=raw.image_type,
                )
            comp = get_comparison_row(raw, comparison_index)
            add_plate_slide(prs, raw, panel_side="right", comparison_row=comp, show_method_comparison=True)
            n_raw += 1
            logging.info("  + [Raw-only] %s | %s | MIC=%s | %s",
                         clean_iso, abx, raw.mic_value or "—", raw.category)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    _cleanup_pptx_temp_files()
    logging.info("Saved raw-only PPTX → %s  (%d slides, %d raw plate slides)",
                 output_path, len(prs.slides), n_raw)
    return output_path


def build_dual_only_pptx(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
) -> Optional[Path]:
    """
    PPTX containing ONLY dual circular slides (WhiteBG + Transparent PNG + center
    Basic_Info). Same style as the master deck dual slides.
    Includes title + per-antibiotic section dividers.
    """
    if not records:
        logging.warning("No images for dual-only PPTX")
        return None

    groups, display_iso = _group_records_by_iso_abx(records)
    by_abx: Dict[str, List[Tuple[str, Dict[str, PlateRecord]]]] = defaultdict(list)
    for (iso_key, abx), type_map in groups.items():
        if IMAGE_TYPE_CIRCULAR_WHITE_JPG in type_map or IMAGE_TYPE_CIRCULAR_PNG in type_map:
            by_abx[abx].append((iso_key, type_map))

    ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in by_abx]
    ordered_abx += sorted(a for a in by_abx if a not in ANTIBIOTIC_ORDER)
    n_dual_pairs = sum(len(v) for v in by_abx.values())

    if dry_run:
        logging.info("DRY-RUN – would create dual-only PPTX %s  (~%d dual slides)",
                     output_path.name, n_dual_pairs)
        return output_path

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    comparison_index = build_comparison_index(comparison)

    n_white = sum(1 for r in records if r.image_type == IMAGE_TYPE_CIRCULAR_WHITE_JPG)
    n_png = sum(1 for r in records if r.image_type == IMAGE_TYPE_CIRCULAR_PNG)
    add_deck_title_slide(
        prs,
        "MIC Info – Dual Circular Plates Only",
        "Neisseria gonorrhoeae  •  White-background JPG + Transparent PNG",
        [
            f"{n_white} white-bg circular  •  {n_png} transparent PNG  •  {len(ordered_abx)} antibiotics",
            "Each slide: dual circular plates + center Basic_Info strip",
        ],
    )
    add_breakpoints_slide(prs)

    n_dual = 0
    for abx in ordered_abx:
        pairs = sorted(by_abx[abx], key=lambda it: natural_isolate_sort_key(it[0]))
        add_section_slide(prs, f"{abx}  –  Dual circular images only", len(pairs),
                          image_type=IMAGE_TYPE_CIRCULAR_PNG)

        for iso_key, type_map in pairs:
            white = type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG)
            png = type_map.get(IMAGE_TYPE_CIRCULAR_PNG)
            raw = type_map.get(IMAGE_TYPE_RAW_JPG)
            info = white or png or raw
            if info is None or (white is None and png is None):
                continue
            clean_iso = display_iso.get((iso_key, abx), info.isolate)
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
            n_dual += 1
            logging.info("  + [Dual-only] %s | %s | white=%s png=%s | MIC=%s | %s",
                         clean_iso, abx,
                         "yes" if white else "no", "yes" if png else "no",
                         dual_info.mic_value or "—", dual_info.category)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    _cleanup_pptx_temp_files()
    logging.info("Saved dual-only PPTX → %s  (%d slides, %d dual plate slides)",
                 output_path, len(prs.slides), n_dual)
    return output_path


def build_circular_transparent_only_pptx(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
) -> Optional[Path]:
    """
    PPTX containing ONLY circular transparent (no-background) PNGs.

    Each plate slide shows:
      • large Circular_Transparent_PNG image
      • Isolate ID, Antibiotic name, McFarland value, MIC value

    Title + breakpoints + per-antibiotic section dividers included.
    Does not modify any other deck builders.
    """
    if not records:
        logging.warning("No images for circular-transparent-only PPTX")
        return None

    # Prefer PNG records; fall back to white circular only if PNG missing for pair
    groups, display_iso = _group_records_by_iso_abx(records)
    by_abx: Dict[str, List[Tuple[str, PlateRecord]]] = defaultdict(list)
    for (iso_key, abx), type_map in groups.items():
        png = type_map.get(IMAGE_TYPE_CIRCULAR_PNG)
        if png is None:
            continue
        # Enrich MIC/McF from sibling types if PNG record lacks them
        for cand in (
            type_map.get(IMAGE_TYPE_RAW_JPG),
            type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG),
            png,
        ):
            if cand is None:
                continue
            if not png.mic_value and cand.mic_value:
                png = PlateRecord(
                    image_path=png.image_path,
                    isolate=png.isolate,
                    antibiotic=png.antibiotic,
                    mic_value=cand.mic_value,
                    category=cand.category if cand.category != "Unknown" else png.category,
                    mcfarland=cand.mcfarland or png.mcfarland,
                    source_folder=png.source_folder,
                    image_type=png.image_type,
                )
            elif not png.mcfarland and cand.mcfarland:
                png = PlateRecord(
                    image_path=png.image_path,
                    isolate=png.isolate,
                    antibiotic=png.antibiotic,
                    mic_value=png.mic_value,
                    category=png.category,
                    mcfarland=cand.mcfarland,
                    source_folder=png.source_folder,
                    image_type=png.image_type,
                )
        by_abx[abx].append((iso_key, png))

    ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in by_abx]
    ordered_abx += sorted(a for a in by_abx if a not in ANTIBIOTIC_ORDER)
    n_png = sum(len(v) for v in by_abx.values())

    if dry_run:
        logging.info(
            "DRY-RUN – would create circular-transparent-only PPTX %s  (~%d PNG slides)",
            output_path.name, n_png,
        )
        return output_path

    if n_png == 0:
        logging.warning("No Circular_Transparent_PNG images – skip circular-PNG-only PPTX")
        return None

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    add_deck_title_slide(
        prs,
        "MIC Info – Circular Transparent PNG Only",
        "Neisseria gonorrhoeae  •  No-background circular plates",
        [
            f"{n_png} circular transparent PNGs  •  {len(ordered_abx)} antibiotics",
            "Each slide: plate image + Isolate ID · Antibiotic · McFarland · MIC",
        ],
    )
    add_breakpoints_slide(prs)

    n_slides = 0
    for abx in ordered_abx:
        pairs = sorted(by_abx[abx], key=lambda it: natural_isolate_sort_key(it[0]))
        add_section_slide(
            prs,
            f"{abx}  –  Circular transparent PNG only",
            len(pairs),
            image_type=IMAGE_TYPE_CIRCULAR_PNG,
        )

        for iso_key, rec in pairs:
            clean_iso = strip_junk_suffixes(
                display_iso.get((iso_key, abx), rec.isolate)
            ) or rec.isolate
            if rec.isolate != clean_iso:
                rec = PlateRecord(
                    image_path=rec.image_path,
                    isolate=clean_iso,
                    antibiotic=rec.antibiotic,
                    mic_value=rec.mic_value,
                    category=rec.category,
                    mcfarland=rec.mcfarland,
                    source_folder=rec.source_folder,
                    image_type=rec.image_type,
                )

            slide = blank_white_slide(prs)

            # Header bar
            header = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.70)
            )
            set_shape_fill(header, RGBColor(0x1A, 0x52, 0x7A))
            header.line.fill.background()
            short = ANTIBIOTIC_SHORT.get(rec.antibiotic, rec.antibiotic[:3].upper())
            add_text_box(
                slide, Inches(0.35), Inches(0.12), Inches(12.5), Inches(0.45),
                f"{clean_iso}  ·  {rec.antibiotic} ({short})  ·  Circular Transparent PNG",
                font_size=20, bold=True, color=RGBColor(255, 255, 255), align=PP_ALIGN.LEFT,
            )

            # Large plate image (left / center)
            plate_size = 5.6
            px, py = 0.45, 1.0
            try:
                tmp_path, _, _ = _prepare_image_for_pptx(rec.image_path, max_px=5000)
                # soft ring behind
                ring = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL,
                    Inches(px - 0.06), Inches(py - 0.06),
                    Inches(plate_size + 0.12), Inches(plate_size + 0.12),
                )
                set_shape_fill(ring, RGBColor(0xD6, 0xE6, 0xF0))
                ring.line.fill.background()
                slide.shapes.add_picture(
                    tmp_path, Inches(px), Inches(py), Inches(plate_size), Inches(plate_size)
                )
            except Exception as e:
                logging.warning(
                    "Circular PNG-only image fail %s × %s: %s",
                    clean_iso, rec.antibiotic, e,
                )
                add_text_box(
                    slide, Inches(px), Inches(py + 2.0), Inches(plate_size), Inches(0.4),
                    f"[missing image: {rec.image_path.name}]",
                    font_size=12, color=RGBColor(0xC0, 0x39, 0x2B), align=PP_ALIGN.CENTER,
                )

            # Info panel (right) – Isolate ID, Antibiotic, McFarland, MIC
            panel_x, panel_w = 6.55, 6.35
            panel_y = 1.05
            card_h = 1.15
            gap = 0.18
            mcf = (rec.mcfarland or "").strip() or "—"
            mic = (rec.mic_value or "").strip() or "—"
            cat = (rec.category or "").strip() or "—"
            rows = [
                ("Isolate ID", clean_iso, RGBColor(0x1A, 0x52, 0x7A)),
                ("Antibiotic", rec.antibiotic, RGBColor(0x1A, 0x52, 0x7A)),
                ("McFarland", mcf, RGBColor(0x16, 0xA0, 0x85)),
                ("Rounded E-strip MIC (µg/mL)", mic, RGBColor(0x8E, 0x44, 0xAD)),
            ]
            for i, (label, value, accent) in enumerate(rows):
                y = panel_y + i * (card_h + gap)
                card = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(panel_x), Inches(y), Inches(panel_w), Inches(card_h),
                )
                set_shape_fill(card, RGBColor(0xF7, 0xFB, 0xFD))
                card.line.color.rgb = RGBColor(0xBD, 0xD7, 0xEB)
                card.line.width = Pt(1.25)
                try:
                    card.adjustments[0] = 0.12
                except Exception:
                    pass
                # accent bar on left of card
                bar = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    Inches(panel_x), Inches(y), Inches(0.12), Inches(card_h),
                )
                set_shape_fill(bar, accent)
                bar.line.fill.background()
                add_text_box(
                    slide, Inches(panel_x + 0.28), Inches(y + 0.12),
                    Inches(panel_w - 0.45), Inches(0.32),
                    label, font_size=13, bold=True, color=RGBColor(0x5D, 0x6D, 0x7E),
                    align=PP_ALIGN.LEFT,
                )
                add_text_box(
                    slide, Inches(panel_x + 0.28), Inches(y + 0.48),
                    Inches(panel_w - 0.45), Inches(0.50),
                    str(value), font_size=22, bold=True, color=RGBColor(0x1A, 0x27, 0x36),
                    align=PP_ALIGN.LEFT,
                )

            # Category badge under header (right)
            cat_color = CATEGORY_COLORS.get(cat, RGBColor(0x7F, 0x8C, 0x8D))
            badge = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(10.6), Inches(0.12), Inches(2.45), Inches(0.46),
            )
            set_shape_fill(badge, cat_color)
            badge.line.fill.background()
            try:
                badge.adjustments[0] = 0.2
            except Exception:
                pass
            add_text_box(
                slide, Inches(10.6), Inches(0.15), Inches(2.45), Inches(0.40),
                cat if cat != "—" else "Unknown",
                font_size=14, bold=True, color=RGBColor(255, 255, 255),
                align=PP_ALIGN.CENTER,
            )

            n_slides += 1
            if n_slides % 20 == 0:
                logging.info(
                    "  … circular PNG-only %d / %d  (%s × %s)",
                    n_slides, n_png, clean_iso, rec.antibiotic,
                )

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    _cleanup_pptx_temp_files()
    logging.info(
        "Saved circular-transparent-only PPTX → %s  (%d slides, %d PNG plate slides)",
        output_path, len(prs.slides), n_slides,
    )
    return output_path


def build_per_isolate_pptx(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
) -> Optional[Path]:
    """
    PPTX arranged like the IsolateID_* folder layout:
      for each isolate → section slide → up to 8 antibiotic plate slides
        (raw with method panel preferred; dual circular when raw missing).

    This mirrors how images are stored under CC_Raw/IsolateID_*/.
    """
    if not records:
        logging.warning("No images for per-isolate PPTX")
        return None

    groups, display_iso = _group_records_by_iso_abx(records)
    # isolate_key → list of (abx, type_map)
    by_iso: Dict[str, Dict[str, Dict[str, PlateRecord]]] = defaultdict(dict)
    for (iso_key, abx), type_map in groups.items():
        by_iso[iso_key][abx] = type_map

    iso_order = sorted(by_iso.keys(), key=natural_isolate_sort_key)
    if dry_run:
        logging.info(
            "DRY-RUN – would create per-isolate PPTX %s  (%d isolates)",
            output_path.name, len(iso_order),
        )
        return output_path

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    comparison_index = build_comparison_index(comparison)

    n_plates = sum(len(v) for v in by_iso.values())
    add_deck_title_slide(
        prs,
        "MIC Info – Per-Isolate Gallery",
        "Neisseria gonorrhoeae  •  one section per isolate  •  all 8 antibiotics",
        [
            f"{len(iso_order)} isolates  •  {n_plates} isolate×antibiotic pairs",
            "Folder-style navigation: Isolate ID → Spectinomycin … Cefepime",
        ],
    )
    add_breakpoints_slide(prs)

    n_raw = n_dual = 0
    for iso_key in iso_order:
        abx_map = by_iso[iso_key]
        # Display name: shortest known isolate string for this key
        disp = display_iso.get((iso_key, next(iter(abx_map.keys())))) if abx_map else iso_key
        for abx, tm in abx_map.items():
            d2 = display_iso.get((iso_key, abx))
            if d2 and (disp is None or len(d2) < len(str(disp))):
                disp = d2
        disp = disp or iso_key
        n_abx = len(abx_map)
        add_section_slide(
            prs,
            f"Isolate {disp}  –  {n_abx} antibiotic plate(s)",
            n_abx,
            image_type="",
        )

        ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in abx_map]
        ordered_abx += sorted(a for a in abx_map if a not in ANTIBIOTIC_ORDER)

        for abx in ordered_abx:
            type_map = abx_map[abx]
            raw = type_map.get(IMAGE_TYPE_RAW_JPG)
            white = type_map.get(IMAGE_TYPE_CIRCULAR_WHITE_JPG)
            png = type_map.get(IMAGE_TYPE_CIRCULAR_PNG)
            clean_iso = display_iso.get((iso_key, abx), disp)

            if raw is not None:
                if raw.isolate != clean_iso:
                    raw = PlateRecord(
                        image_path=raw.image_path, isolate=clean_iso, antibiotic=raw.antibiotic,
                        mic_value=raw.mic_value, category=raw.category, mcfarland=raw.mcfarland,
                        source_folder=raw.source_folder, image_type=raw.image_type,
                    )
                comp = get_comparison_row(raw, comparison_index)
                add_plate_slide(prs, raw, panel_side="right", comparison_row=comp, show_method_comparison=True)
                n_raw += 1
                logging.info("  + [Per-iso RAW] %s | %s | MIC=%s | %s",
                             clean_iso, abx, raw.mic_value or "—", raw.category)
            elif white is not None or png is not None:
                info = white or png
                dual_info = PlateRecord(
                    image_path=info.image_path, isolate=clean_iso, antibiotic=info.antibiotic,
                    mic_value=info.mic_value, category=info.category, mcfarland=info.mcfarland,
                    source_folder=info.source_folder, image_type=info.image_type,
                )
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
                n_dual += 1
                logging.info("  + [Per-iso DUAL] %s | %s | MIC=%s | %s",
                             clean_iso, abx, dual_info.mic_value or "—", dual_info.category)
            else:
                logging.info("  · [Per-iso skip] %s | %s – no plate image", clean_iso, abx)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    _cleanup_pptx_temp_files()
    logging.info(
        "Saved per-isolate PPTX → %s  (%d slides, raw=%d dual=%d, isolates=%d)",
        output_path, len(prs.slides), n_raw, n_dual, len(iso_order),
    )
    return output_path
