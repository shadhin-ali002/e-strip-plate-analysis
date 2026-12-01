"""Word gallery."""
from __future__ import annotations

import logging
import math
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Tuple

from ng_estrip.core.constants import (
    ANTIBIOTIC_ORDER,
    ANTIBIOTIC_SHORT,
    IMAGE_TYPE_CIRCULAR_PNG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
)
from ng_estrip.core.ids import (
    match_isolate_key,
    natural_isolate_sort_key,
    normalize_isolate,
)
from ng_estrip.core.records import (
    BREAKPOINTS_DISPLAY,
    ComparisonRow,
    PlateRecord,
    _is_junk_comparison_row,
    _is_match_stat_row,
    _match_stat_sort_key,
    display_isolate_label,
)

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches as DocxInches
    from docx.shared import Pt as DocxPt
    from docx.shared import RGBColor as DocxRGB
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


def _set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), kwargs.get("val", "single"))
        element.set(qn("w:sz"), str(kwargs.get("sz", 4)))
        element.set(qn("w:color"), kwargs.get("color", "000000"))
        tcBorders.append(element)
    tcPr.append(tcBorders)


def _set_cell_shading(cell, hex_color: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def _cell_text(cell, text, bold=False, size=9, center=True, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = DocxPt(size)
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = color


def build_docx_gallery(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    lookup: Dict[Tuple[str, str], Tuple[str, str]],
    mcfarland: Dict[Tuple[str, str], str],
    output_path: Path,
    dry_run: bool = False,
) -> None:

    if not HAS_DOCX:
        logging.error("python-docx not installed – skip DOCX.  pip install python-docx")
        return

    # DOCX / PDF gallery uses Circular Transparent PNGs only
    # (with clean isolate_antibiotic labeling + McF / MIC / category).
    gallery_recs = [
        r for r in records
        if r.image_type == IMAGE_TYPE_CIRCULAR_PNG
    ]
    if not gallery_recs:
        # fallbacks if transparent PNGs are missing
        gallery_recs = [
            r for r in records
            if r.image_type == IMAGE_TYPE_CIRCULAR_WHITE_JPG
        ]
    if not gallery_recs:
        gallery_recs = [r for r in records if r.image_path.suffix.lower() in {".png", ".jpg", ".jpeg"}]
    if not gallery_recs:
        gallery_recs = list(records)

    by_abx: Dict[str, List[PlateRecord]] = defaultdict(list)
    for r in gallery_recs:
        by_abx[r.antibiotic].append(r)

    ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in by_abx or a in comparison]
    ordered_abx += sorted(
        a for a in set(list(by_abx.keys()) + list(comparison.keys()))
        if a not in ANTIBIOTIC_ORDER
    )

    if dry_run:
        logging.info("DRY-RUN – would create DOCX %s", output_path.name)
        for abx in ordered_abx:
            logging.info("  %-18s  %3d images", abx, len(by_abx.get(abx, [])))
        return

    doc = Document()
    section = doc.sections[0]
    section.page_width = DocxInches(8.27)
    section.page_height = DocxInches(11.69)
    section.left_margin = DocxInches(0.6)
    section.right_margin = DocxInches(0.6)
    section.top_margin = DocxInches(0.6)
    section.bottom_margin = DocxInches(0.6)

    # ----- Title -----
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("MIC Info & Plate Images – All in One")
    run.bold = True
    run.font.size = DocxPt(16)
    run.font.name = "Calibri"

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = sub.add_run("Neisseria gonorrhoeae  •  McFarland  •  E-strip MIC  •  Comparison  •  Plate Gallery")
    run.font.size = DocxPt(11)
    run.font.color.rgb = DocxRGB(0x5D, 0x6D, 0x7E)

    # ----- 1. Overview McFarland / MIC table -----
    h = doc.add_paragraph()
    run = h.add_run("McFarland / MIC Overview (from NG_MIC_AntibioticEstrip_Data)")
    run.bold = True
    run.font.size = DocxPt(12)

    # Collect unique isolates (prefer ATCC first)
    all_isolates = set()
    for (iso, _), _ in lookup.items():
        all_isolates.add(iso)
    for (iso, _), _ in mcfarland.items():
        all_isolates.add(iso)
    # also from records
    for r in records:
        all_isolates.add(normalize_isolate(r.isolate))

    def iso_sort(iso):
        return natural_isolate_sort_key(iso)

    sorted_isos = sorted(all_isolates, key=iso_sort)
    # limit display if huge


    abx_cols = list(ANTIBIOTIC_ORDER)
    n_cols = 1 + len(abx_cols)
    overview = doc.add_table(rows=1 + len(sorted_isos), cols=n_cols)
    overview.style = "Table Grid"
    overview.alignment = WD_TABLE_ALIGNMENT.CENTER

    # header
    hdr = overview.rows[0]
    _cell_text(hdr.cells[0], "Isolate ID", bold=True, size=8)
    _set_cell_shading(hdr.cells[0], "1A527A")
    for ci, abx in enumerate(abx_cols):
        _cell_text(hdr.cells[ci + 1], f"{ANTIBIOTIC_SHORT.get(abx, abx[:3])}\n(McF / MIC)", bold=True, size=7)
        _set_cell_shading(hdr.cells[ci + 1], "1A527A")
        for p in hdr.cells[ci + 1].paragraphs:
            for r in p.runs:
                r.font.color.rgb = DocxRGB(0xFF, 0xFF, 0xFF)
        for p in hdr.cells[0].paragraphs:
            for r in p.runs:
                r.font.color.rgb = DocxRGB(0xFF, 0xFF, 0xFF)

    for ri, iso in enumerate(sorted_isos):
        row = overview.rows[ri + 1]
        # display-friendly isolate name
        display = iso
        for r in records:
            if normalize_isolate(r.isolate) == iso:
                display = r.isolate
                break
        _cell_text(row.cells[0], display, bold=True, size=8)
        for ci, abx in enumerate(abx_cols):
            key = (iso, abx)
            mcf = mcfarland.get(key, "")
            mic_cat = lookup.get(key, ("", ""))
            mic = mic_cat[0] if mic_cat else ""
            if mcf and mic:
                cell_val = f"{mcf} / {mic}"
            elif mcf:
                cell_val = f"{mcf} /"
            elif mic:
                cell_val = f"/ {mic}"
            else:
                cell_val = "—"
            _cell_text(row.cells[ci + 1], cell_val, size=7)

    doc.add_paragraph()

    # ----- 2. Breakpoints table (native built table – CLSI M100-Ed36) -----
    h = doc.add_paragraph()
    run = h.add_run("Interpretive Categories and MIC Breakpoints, μg/mL")
    run.bold = True
    run.font.size = DocxPt(12)

    note = doc.add_paragraph()
    run = note.add_run(
        "CLSI M100-Ed36 interpretive categories for N. gonorrhoeae. "
        "Azithromycin and Cefepime are susceptible-only (values above S are Nonsusceptible). "
        "QC range = ATCC 49226 accepted MIC range."
    )
    run.font.size = DocxPt(8)
    run.font.color.rgb = DocxRGB(0x5D, 0x6D, 0x7E)

    bp_table = doc.add_table(rows=1 + len(BREAKPOINTS_DISPLAY), cols=7)
    bp_table.style = "Table Grid"
    bp_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    bp_headers = [
        "#", "Antimicrobial", "Abbreviation",
        "S Rounded E-strip MIC (µg/mL)", "I Rounded E-strip MIC (µg/mL)", "R / NS Rounded E-strip MIC (µg/mL)",
        "ATCC 49226 QC Range (µg/mL)",
    ]
    for ci, htxt in enumerate(bp_headers):
        _cell_text(bp_table.rows[0].cells[ci], htxt, bold=True, size=8)
        _set_cell_shading(bp_table.rows[0].cells[ci], "1A527A")
        for p in bp_table.rows[0].cells[ci].paragraphs:
            for r in p.runs:
                r.font.color.rgb = DocxRGB(0xFF, 0xFF, 0xFF)
    for ri, rowdata in enumerate(BREAKPOINTS_DISPLAY):
        for ci, val in enumerate(rowdata):
            _cell_text(bp_table.rows[ri + 1].cells[ci], val, size=8)
            if ri % 2 == 1:
                _set_cell_shading(bp_table.rows[ri + 1].cells[ci], "F4F6F7")

    doc.add_paragraph()


    # ----- 3+4. Per antibiotic: comparison table THEN image gallery -----
    # (user request: not all comparisons first, then all images)
    # Larger images so E-strip scale remains readable after PDF export
    img_size = DocxInches(2.35)
    n_cols = 3

    for abx in ordered_abx:
        # --- Comparison chart for this antibiotic ---
        rows = comparison.get(abx, [])
        # Drop SUMMARY / total only; KEEP Match (n) / Match (%) / Not_Match (n) / Not_Match (%)
        kept = []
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
        data_rows = [r for r in kept if not _is_match_stat_row(r.isolate)]
        stat_rows = sorted(
            [r for r in kept if _is_match_stat_row(r.isolate)],
            key=lambda r: _match_stat_sort_key(r.isolate),
        )
        rows = data_rows + stat_rows
        h = doc.add_paragraph()
        run = h.add_run(f"Recorded AST and WGS comparison ({abx})")
        run.bold = True
        run.font.size = DocxPt(12)

        short = ANTIBIOTIC_SHORT.get(abx, abx[:3].upper())
        headers = [
            "Isolate Id", "McFarland",
            f"EST_{short}_(μg/ml)", f"EST_{short}",
            f"DD_{short}", f"AD_{short}_()", f"AD_{short}",
            f"WGS_{short}",
            f"EST_vs_DD_{short}", f"EST_vs_AD_{short}", f"AD_vs_DD_{short}",
        ]

        if not rows:
            iso_keys = sorted(
                {k[0] for k in lookup if k[1] == abx} | {k[0] for k in mcfarland if k[1] == abx},
                key=iso_sort,
            )
            if not iso_keys:
                p0 = doc.add_paragraph()
                run = p0.add_run("(No comparison / MIC data available for this antibiotic yet.)")
                run.font.size = DocxPt(9)
                run.font.color.rgb = DocxRGB(0x7F, 0x8C, 0x8D)
            else:
                rows = []
                for iso in iso_keys:
                    mic, cat = lookup.get((iso, abx), ("", ""))
                    mcf = mcfarland.get((iso, abx), "")
                    display = iso
                    for r in records:
                        if match_isolate_key(r.isolate) == match_isolate_key(iso) and r.antibiotic == abx:
                            display = r.isolate
                            break
                    rows.append(ComparisonRow(
                        isolate=display,
                        mcfarland=mcf,
                        est_mic=mic,
                        est_cat=cat if cat not in ("Unknown", "") else "",
                    ))

        if rows:
            table = doc.add_table(rows=1 + len(rows), cols=11)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER

            for ci, htxt in enumerate(headers):
                _cell_text(table.rows[0].cells[ci], htxt, bold=True, size=7)
                _set_cell_shading(table.rows[0].cells[ci], "2C3E50")
                for p0 in table.rows[0].cells[ci].paragraphs:
                    for r0 in p0.runs:
                        r0.font.color.rgb = DocxRGB(0xFF, 0xFF, 0xFF)

            for ri, rec in enumerate(rows):
                vals = [
                    rec.isolate,
                    rec.mcfarland or "",
                    rec.est_mic or "",
                    rec.est_cat or "",
                    rec.dd_cat or "",
                    rec.ad_mic or "",
                    rec.ad_cat or "",
                    rec.wgs_cat or "",
                    rec.est_vs_dd or "",
                    rec.est_vs_ad or "",
                    rec.ad_vs_dd or "",
                ]
                for ci, val in enumerate(vals):
                    _cell_text(table.rows[ri + 1].cells[ci], val if val else "", size=7)

        doc.add_paragraph()

        # --- Plate images for this antibiotic (right after its comparison table) ---
        plates = sorted(by_abx.get(abx, []), key=lambda r: natural_isolate_sort_key(r.isolate))
        h = doc.add_paragraph()
        run = h.add_run(
            f"Plate Images of {abx}  ({len(plates)} plates – Circular Transparent PNG)"
        )
        run.bold = True
        run.font.size = DocxPt(12)

        if not plates:
            p0 = doc.add_paragraph()
            run = p0.add_run("(No circular transparent PNG plates found for this antibiotic.)")
            run.font.size = DocxPt(9)
            run.font.color.rgb = DocxRGB(0x7F, 0x8C, 0x8D)
            doc.add_paragraph()
            continue

        n_rows = math.ceil(len(plates) / n_cols)
        table = doc.add_table(rows=n_rows, cols=n_cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True

        for idx, rec in enumerate(plates):
            ri, ci = divmod(idx, n_cols)
            cell = table.cell(ri, ci)
            cell.text = ""
            p0 = cell.paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Label: Isolate_ABX
            run = p0.add_run(f"{display_isolate_label(rec)}")
            run.bold = True
            run.font.size = DocxPt(9)
            run.font.name = "Calibri"
            p0.add_run("\n")

            try:
                run = p0.add_run()
                run.add_picture(str(rec.image_path), width=img_size, height=img_size)
            except Exception as e:
                logging.warning("DOCX image skip %s: %s", rec.image_path.name, e)
                p0.add_run(f"[missing: {rec.image_path.name}]")

            # Below every image: McFarland, MIC, Interpretation
            p0.add_run("\n")
            mcf = rec.mcfarland if rec.mcfarland not in (None, "") else "—"
            mic = rec.mic_value if rec.mic_value not in (None, "") else "—"
            cat = rec.category if rec.category not in (None, "", "Unknown") else "—"
            run = p0.add_run(f"McF {mcf}  ·  MIC {mic}  ·  {cat}")
            run.font.size = DocxPt(8)
            run.font.color.rgb = DocxRGB(0x5D, 0x6D, 0x7E)

            _set_cell_border(cell, sz=4, color="CCCCCC")

        for idx in range(len(plates), n_rows * n_cols):
            ri, ci = divmod(idx, n_cols)
            cell = table.cell(ri, ci)
            cell.text = ""
            _set_cell_border(cell, sz=4, color="CCCCCC")

        doc.add_paragraph()

    note = doc.add_paragraph()
    run = note.add_run(
        "Note: Plate images are the circular transparent (no-background) labeled PNGs. "
        "E-strip photo labels use the rounded E-strip MIC and E-strip McFarland from the master workbook. "
        "Disk diffusion, agar dilution and recorded WGS predictions come from "
        "their respective master-workbook sheets. "
        "Azithromycin and Cefepime use CLSI susceptible-only breakpoints: "
        "MIC ≤ S → Sensitive; MIC > S → Nonsusceptible (NS) — Intermediate/Resistant "
        "are not applicable. "
        "PDF tip: when converting this DOCX to PDF in Word, choose "
        "File → Export → Create PDF/XPS → Options → Optimize for: High quality print "
        "(or uncheck Minimum size). Default Word PDF export downsamples images and "
        "makes E-strip scale lines unreadable when zoomed."
    )
    run.font.size = DocxPt(8)
    run.font.color.rgb = DocxRGB(0x7F, 0x8C, 0x8D)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    logging.info("Saved DOCX → %s", output_path)
