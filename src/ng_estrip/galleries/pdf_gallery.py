"""PDF gallery."""
from __future__ import annotations

import logging
import tempfile
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image as PILImage

from ng_estrip.core.constants import (
    ANTIBIOTIC_ORDER,
    ANTIBIOTIC_SHORT,
    IMAGE_TYPE_CIRCULAR_PNG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
)
from ng_estrip.core.ids import (
    natural_isolate_sort_key,
    normalize_isolate,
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
from ng_estrip.io.photo_index import (
    strip_junk_suffixes,
)


def build_native_pdf_gallery(
    records: List[PlateRecord],
    comparison: Dict[str, List[ComparisonRow]],
    output_path: Path,
    dry_run: bool = False,
    lookup: Optional[Dict[Tuple[str, str], Tuple[str, str]]] = None,
    mcfarland: Optional[Dict[Tuple[str, str], str]] = None,
) -> Optional[Path]:
    """
    High-resolution native PDF gallery (reportlab) – ≥300 DPI images.
    Layout mirrors DOCX: (1) McFarland/MIC Overview, (2) Breakpoints table,
    then per-antibiotic comparison + circular PNG grid.
    """
    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import inch
        from reportlab.platypus import (
            Image as RLImage,
        )
        from reportlab.platypus import (
            PageBreak,
            Paragraph,
            SimpleDocTemplate,
            Spacer,
            Table,
            TableStyle,
        )
    except ImportError:
        logging.warning("reportlab not installed – skip native PDF.  pip install reportlab")
        return None

    lookup = lookup or {}
    mcfarland = mcfarland or {}

    gallery_recs = [r for r in records if r.image_type == IMAGE_TYPE_CIRCULAR_PNG]
    if not gallery_recs:
        gallery_recs = [r for r in records if r.image_type == IMAGE_TYPE_CIRCULAR_WHITE_JPG]
    if not gallery_recs:
        gallery_recs = list(records)

    by_abx: Dict[str, List[PlateRecord]] = defaultdict(list)
    for r in gallery_recs:
        by_abx[r.antibiotic].append(r)

    ordered_abx = [a for a in ANTIBIOTIC_ORDER if a in by_abx or a in comparison]
    ordered_abx += sorted(a for a in set(list(by_abx.keys()) + list(comparison.keys())) if a not in ANTIBIOTIC_ORDER)

    if dry_run:
        logging.info("DRY-RUN – would create native PDF %s", output_path.name)
        return output_path

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    page_w, page_h = A4
    margin = 0.50 * inch
    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=A4,
        leftMargin=margin,
        rightMargin=margin,
        topMargin=margin,
        bottomMargin=margin,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleCenter", parent=styles["Heading1"],
        fontSize=14, alignment=TA_CENTER, spaceAfter=4, textColor=colors.HexColor("#1A527A"),
    )
    sub_style = ParagraphStyle(
        "SubCenter", parent=styles["Normal"],
        fontSize=9, alignment=TA_CENTER, textColor=colors.HexColor("#5D6D7E"), spaceAfter=10,
    )
    h_style = ParagraphStyle(
        "AbxHead", parent=styles["Heading2"],
        fontSize=11, textColor=colors.HexColor("#1A527A"), spaceBefore=8, spaceAfter=4,
    )
    cell_style = ParagraphStyle(
        "Cell", parent=styles["Normal"], fontSize=7, alignment=TA_CENTER, leading=9,
    )
    cap_style = ParagraphStyle(
        "Cap", parent=styles["Normal"], fontSize=7, alignment=TA_CENTER, leading=9,
        textColor=colors.HexColor("#5D6D7E"),
    )

    story = []
    story.append(Paragraph("MIC Info &amp; Plate Images – All in One", title_style))
    story.append(Paragraph(
        "Neisseria gonorrhoeae  •  McFarland  •  E-strip MIC  •  Comparison  •  Plate Gallery",
        sub_style,
    ))
    story.append(Paragraph(
        "<i>Native high-resolution PDF (≥300 DPI – E-strip scale &amp; colonies readable when zoomed)</i>",
        sub_style,
    ))

    usable_w = page_w - 2 * margin
    all_tmp_pdf_imgs: List[str] = []

    # ========== 1. McFarland / MIC Overview (same as DOCX first table) ==========
    story.append(Paragraph("McFarland / MIC Overview (from NG_MIC_AntibioticEstrip_Data)", h_style))
    all_isolates = set()
    for (iso, _), _ in lookup.items():
        all_isolates.add(iso)
    for (iso, _), _ in mcfarland.items():
        all_isolates.add(iso)
    for r in records:
        all_isolates.add(normalize_isolate(r.isolate))
    sorted_isos = sorted(all_isolates, key=natural_isolate_sort_key)

    abx_cols = list(ANTIBIOTIC_ORDER)
    ov_hdr = ["Isolate ID"] + [f"{ANTIBIOTIC_SHORT.get(a, a[:3])}\n(McF/MIC)" for a in abx_cols]
    ov_data = [ov_hdr]
    for iso in sorted_isos:
        display = iso
        for r in records:
            if normalize_isolate(r.isolate) == iso:
                display = strip_junk_suffixes(r.isolate) or r.isolate
                break
        row_vals = [display]
        for abx in abx_cols:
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
            row_vals.append(cell_val)
        ov_data.append(row_vals)
    if len(ov_data) > 1:
        n_c = len(ov_hdr)
        col_ws = [usable_w * 0.16] + [usable_w * 0.84 / (n_c - 1)] * (n_c - 1)
        ot = Table(ov_data, colWidths=col_ws, repeatRows=1)
        ot.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1A527A")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 6),
            ("FONTSIZE", (0, 1), (-1, -1), 6),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CCCCCC")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F6F7")]),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        story.append(ot)
    else:
        story.append(Paragraph("(No overview MIC/McFarland data.)", cell_style))
    story.append(Spacer(1, 10))

    # ========== 2. Breakpoints table (native – CLSI M100-Ed36) ==========
    story.append(Paragraph("Interpretive Categories and MIC Breakpoints, μg/mL", h_style))
    story.append(Paragraph(
        "CLSI M100-Ed36 interpretive categories for N. gonorrhoeae. "
        "Azithromycin and Cefepime are susceptible-only (values above S are Nonsusceptible). "
        "QC range = ATCC 49226 accepted MIC range.",
        cell_style,
    ))
    story.append(Spacer(1, 6))
    bp_hdr = ["#", "Antimicrobial", "Abbrev", "S MIC", "I MIC", "R / NS MIC", "ATCC 49226 QC"]
    bp_data = [bp_hdr]
    for rowdata in BREAKPOINTS_DISPLAY:
        bp_data.append(list(rowdata))
    bp_ws = [usable_w * x for x in (0.06, 0.20, 0.10, 0.14, 0.14, 0.14, 0.22)]
    bt = Table(bp_data, colWidths=bp_ws, repeatRows=1)
    bt.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1A527A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("FONTSIZE", (0, 1), (-1, -1), 8),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CCCCCC")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F6F7")]),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(bt)
    story.append(PageBreak())

    # ========== 3+. Per-antibiotic comparison + high-res plate grid ==========
    # Use larger display box + ≥400 DPI source pixels (near-original quality; size OK)
    img_side = 2.35 * inch
    n_cols = 3
    # 2.35" @ 600 DPI → near-original fidelity for E-strip scale / colonies
    target_px = int(round(2.35 * 600))

    for abx in ordered_abx:
        # KEEP Match / Not_Match footer rows with numeric counts from Excel
        kept = []
        for r in comparison.get(abx, []):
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
        story.append(Paragraph(f"Recorded AST and WGS comparison ({abx})", h_style))
        short = ANTIBIOTIC_SHORT.get(abx, abx[:3].upper())
        if rows:
            hdr = [
                "Isolate", "McF", f"EST_{short}", "EST", "DD", f"AD_{short}", "AD",
                "WGS", "E_vs_DD", "E_vs_AD", "AD_vs_DD",
            ]
            data = [hdr]
            for rec in rows:
                if _is_match_stat_row(rec.isolate):
                    def _raw(v):
                        return str(v).strip() if v not in (None, "") else ""
                    data.append([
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
                    ])
                else:
                    data.append([
                        rec.isolate,
                        rec.mcfarland or "",
                        rec.est_mic or "",
                        _cat_abbrev(rec.est_cat),
                        _cat_abbrev(rec.dd_cat),
                        rec.ad_mic or "",
                        _cat_abbrev(rec.ad_cat),
                        _cat_abbrev(rec.wgs_cat),
                        _norm_vs_label(rec.est_vs_dd) if rec.est_vs_dd else "",
                        _norm_vs_label(rec.est_vs_ad) if rec.est_vs_ad else "",
                        _norm_vs_label(rec.ad_vs_dd) if rec.ad_vs_dd else "",
                    ])
            col_ws = [usable_w * x for x in (0.14, 0.08, 0.10, 0.07, 0.07, 0.10, 0.07, 0.07, 0.10, 0.10, 0.10)]
            t = Table(data, colWidths=col_ws, repeatRows=1)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2C3E50")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 7),
                ("FONTSIZE", (0, 1), (-1, -1), 7),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CCCCCC")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F6F7")]),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]))
            story.append(t)
        else:
            story.append(Paragraph("(No comparison data for this antibiotic.)", cell_style))

        story.append(Spacer(1, 6))
        plates = sorted(by_abx.get(abx, []), key=lambda r: natural_isolate_sort_key(r.isolate))
        story.append(Paragraph(
            f"Plate Images of {abx}  ({len(plates)} plates – Circular Transparent PNG, ≥600 DPI)",
            h_style,
        ))
        if not plates:
            story.append(Paragraph("(No circular PNG plates found.)", cell_style))
            story.append(PageBreak())
            continue

        tmp_pdf_imgs: List[str] = []
        grid_row = []
        grid_rows = []
        for idx, rec in enumerate(plates):
            cell_flow = []
            label = display_isolate_label(rec)
            cell_flow.append(Paragraph(f"<b>{label}</b>", cell_style))
            try:
                pil = PILImage.open(rec.image_path)
                if pil.mode in ("RGBA", "LA", "P"):
                    bg = PILImage.new("RGB", pil.size, (255, 255, 255))
                    if pil.mode == "P":
                        pil = pil.convert("RGBA")
                    if pil.mode in ("RGBA", "LA"):
                        bg.paste(pil, mask=pil.split()[-1])
                    else:
                        bg.paste(pil)
                    pil = bg
                elif pil.mode != "RGB":
                    pil = pil.convert("RGB")
                w0, h0 = pil.size
                # Never downsample below target_px; upscale small sources with LANCZOS
                scale = target_px / float(max(w0, h0))
                if abs(scale - 1.0) > 0.02:
                    new_size = (max(1, int(w0 * scale)), max(1, int(h0 * scale)))
                    pil = pil.resize(new_size, PILImage.LANCZOS)
                tmp = tempfile.NamedTemporaryFile(suffix=".jpg", delete=False)
                tmp_path = tmp.name
                tmp.close()
                # quality=98 + explicit 480 DPI metadata for near-original strip / colony detail
                pil.save(tmp_path, format="JPEG", quality=100, dpi=(600, 600), optimize=False, subsampling=0)
                tmp_pdf_imgs.append(tmp_path)
                all_tmp_pdf_imgs.append(tmp_path)
                img = RLImage(tmp_path, width=img_side, height=img_side, kind="proportional")
                cell_flow.append(img)
            except Exception as e:
                logging.warning("Native PDF image skip %s: %s", rec.image_path.name, e)
                cell_flow.append(Paragraph(f"[missing: {rec.image_path.name}]", cell_style))
            mcf = rec.mcfarland if rec.mcfarland not in (None, "") else "—"
            mic = rec.mic_value if rec.mic_value not in (None, "") else "—"
            cat = rec.category if rec.category not in (None, "", "Unknown") else "—"
            cell_flow.append(Paragraph(f"McF {mcf}  ·  MIC {mic}  ·  {cat}", cap_style))
            grid_row.append(cell_flow)
            if len(grid_row) == n_cols:
                grid_rows.append(grid_row)
                grid_row = []
        if grid_row:
            while len(grid_row) < n_cols:
                grid_row.append([])
            grid_rows.append(grid_row)

        for gr in grid_rows:
            gt = Table([gr], colWidths=[usable_w / n_cols] * n_cols)
            gt.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#CCCCCC")),
            ]))
            story.append(gt)
            story.append(Spacer(1, 4))

        story.append(PageBreak())

    try:
        doc.build(story)
        if output_path.exists() and output_path.stat().st_size > 1024:
            logging.info("Native 300-DPI PDF (reportlab) → %s  (%d bytes)", output_path, output_path.stat().st_size)
            return output_path
    except Exception as e:
        logging.warning("Native reportlab PDF failed: %s", e)
    finally:
        for p in all_tmp_pdf_imgs:
            try:
                Path(p).unlink(missing_ok=True)
            except Exception:
                pass
    return None
