"""Radial infographic panels drawn with matplotlib."""
from __future__ import annotations

from pathlib import Path
from typing import Optional

import matplotlib
import matplotlib.pyplot as plt
import numpy as _np
from matplotlib.colors import to_rgb
from matplotlib.lines import Line2D
from matplotlib.patches import Circle, FancyBboxPatch, Polygon, Rectangle, Wedge
from PIL import Image as PILImage

from ng_estrip.core.records import (
    ComparisonRow,
    PlateRecord,
    _norm_vs_label,
    _pair_agree,
)
from ng_estrip.io.photo_index import (
    strip_junk_suffixes,
)

matplotlib.use("Agg")
HAS_MATPLOTLIB = True
_PANEL_FS = dict(
    title=37, subtitle=15.5, badge=20,
    label=14, value=25, mic=60, mic_badge=17, strip=14,
    tbl_title=17, tbl_head=15.5, tbl_cell=16, pill=12.5,
)


_PANEL_STYLES = {
    "style2": dict(
        name="Style 2 – Clean & Modern (white)",
        bg1="#FFFFFF", bg2="#D8E8F8",
        card="#FFFFFF", card_edge="#BCD6EE", card_lw=1.6,
        head1="#0A4FA8", head2="#1E8BE0",
        hero1="#0B63CE", hero2="#2E9BEA",
        title="#FFFFFF", subtitle="#CFE6FF",
        label="#4E7398", value="#0C2742",
        accent="#0B63CE", accent_soft="#E4F0FC", chip_edge="#9EC8EE",
        leader="#79A9D6", ring="#0B63CE", ring2="#BBD7F0", tick="#5E9AD2",
        glow="#7FB4E4", glow_a=0.16,
        green="#12A150", green_bg="#D6F6E2", green_edge="#66CD9A",
        tbl1="#12345C", tbl2="#2E6BA8",
        tbl_head_bg="#E7F1FA", tbl_head_txt="#12345C",
        row_a="#FFFFFF", row_b="#F0F7FD", grid="#C6DAEC",
        hit_bg="#D6F6E2", hit_txt="#12A150",
        strip_bg="#FFFFFF", strip_txt="#0C2742", strip_alpha=0.94,
        shadow="#93B4CE", shadow_a=0.30,
    ),
    "style3": dict(
        name="Style 3 – Dark Theme (elegant & scientific)",
        bg1="#0A2036", bg2="#020A14",
        card="#0C2339", card_edge="#1E507E", card_lw=1.6,
        head1="#06263F", head2="#0D4E74",
        hero1="#0B4160", hero2="#116C8F",
        title="#FFFFFF", subtitle="#8FD6F2",
        label="#82AECF", value="#EAF6FF",
        accent="#22D3EE", accent_soft="#0D3149", chip_edge="#1E6A8C",
        leader="#2E85B4", ring="#22D3EE", ring2="#123F5A", tick="#2E85B4",
        glow="#22D3EE", glow_a=0.13,
        green="#25D366", green_bg="#0D3D28", green_edge="#25D366",
        tbl1="#0C3B5C", tbl2="#12658F",
        tbl_head_bg="#102F4A", tbl_head_txt="#9FD8F0",
        row_a="#0C2339", row_b="#0F2C46", grid="#1E507E",
        hit_bg="#0D3D28", hit_txt="#25D366",
        strip_bg="#04121F", strip_txt="#EAF6FF", strip_alpha=0.90,
        shadow="#000000", shadow_a=0.35,
    ),
}


def _panel_rbox(ax, x, y, w, h, fc, ec, lw=1.2, r=0.16, z=2, alpha=1.0):
    r = min(r, w / 2 - 1e-3, h / 2 - 1e-3)
    p = FancyBboxPatch(
        (x + r, y + r), w - 2 * r, h - 2 * r,
        boxstyle=f"round,pad={r},rounding_size={r}",
        fc=fc, ec=ec, lw=lw, zorder=z, alpha=alpha,
    )
    ax.add_patch(p)
    return p


def _panel_grad_box(ax, x, y, w, h, c1, c2, r=0.18, z=3, ec=None, lw=0, vertical=False):
    g = _np.linspace(0, 1, 256)
    g = g.reshape(-1, 1) if vertical else g.reshape(1, -1)
    rgb1, rgb2 = _np.array(to_rgb(c1)), _np.array(to_rgb(c2))
    img = rgb1 + (rgb2 - rgb1) * g[..., None]
    clip = _panel_rbox(ax, x, y, w, h, "none", ec or "none", lw, r=r, z=z)
    im = ax.imshow(img, extent=[x, x + w, y, y + h], zorder=z, aspect="auto",
                   interpolation="bilinear")
    im.set_clip_path(clip)
    return clip


def _panel_bg_gradient(ax, S):
    g = _np.linspace(0, 1, 256).reshape(-1, 1)
    rgb1, rgb2 = _np.array(to_rgb(S["bg1"])), _np.array(to_rgb(S["bg2"]))
    ax.imshow(rgb1 + (rgb2 - rgb1) * g[..., None], extent=[0, 16, 0, 9],
              zorder=0, aspect="auto", interpolation="bilinear")


def _panel_icon(ax, kind, cx, cy, s, col, z=6):
    u = s / 2.0
    lw = max(1.2, s * 1.6)
    L = lambda xs, ys: ax.add_line(Line2D(xs, ys, color=col, lw=lw, zorder=z,
                                          solid_capstyle="round"))
    if kind == "flask":
        L([cx - .45 * u, cx + .45 * u], [cy + u, cy + u])
        L([cx - .22 * u, cx - .22 * u], [cy + u, cy + .25 * u])
        L([cx + .22 * u, cx + .22 * u], [cy + u, cy + .25 * u])
        ax.add_patch(Polygon(
            [[cx - .22 * u, cy + .25 * u], [cx + .22 * u, cy + .25 * u],
             [cx + .85 * u, cy - u], [cx - .85 * u, cy - u]],
            closed=True, fc=col, ec=col, lw=lw, zorder=z, alpha=.85))
    elif kind == "drop":
        ax.add_patch(Polygon(
            [[cx, cy + u], [cx + .75 * u, cy - .1 * u], [cx - .75 * u, cy - .1 * u]],
            closed=True, fc=col, ec="none", zorder=z))
        ax.add_patch(Circle((cx, cy - .28 * u), .72 * u, fc=col, ec="none", zorder=z))
    elif kind == "people":
        for dx, sc in ((-.52, .78), (.52, .78), (0., 1.0)):
            ax.add_patch(Circle((cx + dx * u, cy + .40 * u * sc), .30 * u * sc,
                                fc=col, ec="none", zorder=z))
            ax.add_patch(Wedge((cx + dx * u, cy - .25 * u), .52 * u * sc, 15, 165,
                               fc=col, ec="none", zorder=z))
    elif kind == "id":
        for i, wdt in enumerate([1, 2, 1, 3, 1, 2]):
            x = cx - .85 * u + i * .3 * u
            if wdt == 1:
                L([x, x], [cy - .75 * u, cy + .75 * u])
            else:
                ax.add_patch(Rectangle((x - .05 * u, cy - .75 * u), .10 * u * wdt,
                                       1.5 * u, fc=col, ec="none", zorder=z))
    elif kind == "calendar":
        ax.add_patch(Rectangle((cx - .8 * u, cy - .8 * u), 1.6 * u, 1.45 * u,
                               fc="none", ec=col, lw=lw, zorder=z))
        ax.add_patch(Rectangle((cx - .8 * u, cy + .25 * u), 1.6 * u, .4 * u,
                               fc=col, ec=col, lw=lw, zorder=z))
        for dx in (-.4, .1, .55):
            ax.add_patch(Circle((cx + dx * u, cy - .25 * u), .12 * u, fc=col, ec="none", zorder=z))
    elif kind == "pin":
        ax.add_patch(Polygon(
            [[cx, cy - u], [cx - .55 * u, cy + .1 * u], [cx + .55 * u, cy + .1 * u]],
            closed=True, fc=col, ec="none", zorder=z))
        ax.add_patch(Circle((cx, cy + .3 * u), .62 * u, fc=col, ec="none", zorder=z))
        ax.add_patch(Circle((cx, cy + .3 * u), .24 * u, fc="white", ec="none", zorder=z + .1))
    elif kind == "swab":
        ax.add_patch(FancyBboxPatch(
            (cx - .28 * u, cy - .9 * u), .56 * u, 1.3 * u,
            boxstyle="round,pad=0,rounding_size=0.06",
            fc=col, ec="none", zorder=z, alpha=.85))
        ax.add_patch(Circle((cx, cy + .62 * u), .34 * u, fc=col, ec="none", zorder=z))


def _panel_circular_plate(ax, img_path, cx, cy, r, S):
    for k in range(9):
        ax.add_patch(Circle((cx, cy), r * (1.02 + 0.035 * k), fc=S["glow"],
                            ec="none", alpha=S["glow_a"] * (1 - k / 9) * 0.9, zorder=1))
    im = PILImage.open(img_path).convert("RGB")
    w, h = im.size
    s = min(w, h)
    im = im.crop(((w - s) // 2, (h - s) // 2, (w + s) // 2, (h + s) // 2))
    obj = ax.imshow(_np.asarray(im), extent=[cx - r, cx + r, cy - r, cy + r], zorder=3)
    obj.set_clip_path(Circle((cx, cy), r, transform=ax.transData))
    ax.add_patch(Circle((cx, cy), r * 1.035, fc="none", ec=S["ring2"], lw=7, zorder=4))
    ax.add_patch(Circle((cx, cy), r * 1.005, fc="none", ec=S["ring"], lw=3.0, zorder=5))
    for i in range(72):
        a = _np.deg2rad(i * 5)
        big = i % 6 == 0
        r0, r1 = r * 1.085, r * (1.145 if big else 1.115)
        ax.add_line(Line2D(
            [cx + r0 * _np.cos(a), cx + r1 * _np.cos(a)],
            [cy + r0 * _np.sin(a), cy + r1 * _np.sin(a)],
            color=S["tick"], lw=2.0 if big else 1.0,
            alpha=0.9 if big else 0.5, zorder=4))
    ax.add_patch(Circle((cx, cy), r * 1.165, fc="none", ec=S["tick"],
                        lw=1.0, alpha=0.45, zorder=4))


def _panel_leader(ax, cx, cy, r, px, py, S):
    dx, dy = px - cx, py - cy
    d = _np.hypot(dx, dy) or 1.0
    sx, sy = cx + dx / d * r * 1.18, cy + dy / d * r * 1.18
    ax.add_line(Line2D([sx, px], [sy, py], color=S["leader"], lw=1.9,
                       zorder=2, solid_capstyle="round"))
    ax.add_patch(Circle((sx, sy), 0.105, fc=S["ring"], ec="none", alpha=0.25, zorder=6))
    ax.add_patch(Circle((sx, sy), 0.062, fc=S["ring"], ec="none", zorder=6))
    ax.add_patch(Circle((px, py), 0.062, fc=S["leader"], ec="none", zorder=6))


def _panel_bubble(ax, x, y, w, h, label, value, S, ic=None, side="left", hero=False):
    """MIC hero card = value only (no category badge). Category is header-only."""
    ax.add_patch(FancyBboxPatch(
        (x + 0.22, y - 0.08 + 0.22), w - 0.44, h - 0.44,
        boxstyle="round,pad=0.22,rounding_size=0.22",
        fc=S["shadow"], ec="none", alpha=S["shadow_a"], zorder=1))
    if hero:
        _panel_grad_box(ax, x, y, w, h, S["hero1"], S["hero2"], r=0.22, z=2)
        lab_c, val_c, chip_fc, chip_ec, ic_c = "#DCEEFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", S["hero1"]
    else:
        _panel_rbox(ax, x, y, w, h, S["card"], S["card_edge"], S["card_lw"], r=0.22, z=2)
        lab_c, val_c = S["label"], S["value"]
        chip_fc, chip_ec, ic_c = S["accent_soft"], S["chip_edge"], S["accent"]

    chip_x = x + 0.62
    chip_r = 0.34 if not hero else 0.30
    cy_chip = y + h - 0.52 if hero else y + h / 2
    ax.add_patch(Circle((chip_x, cy_chip), chip_r, fc=chip_fc, ec=chip_ec,
                        lw=1.3, zorder=3, alpha=1.0))
    if ic:
        _panel_icon(ax, ic, chip_x, cy_chip, chip_r * 1.05, ic_c, z=5)

    tx = x + 1.22
    FS = _PANEL_FS
    if hero:
        ax.text(tx, y + h - 0.52, label, color=lab_c, fontsize=FS["label"],
                fontweight="bold", va="center", ha="left", zorder=4)
        # Value only — no category badge inside MIC card
        ax.text(x + 0.55, y + 0.55, value, color=val_c, fontsize=FS["mic"],
                fontweight="bold", va="center", ha="left", zorder=4)
    else:
        ax.text(tx, y + h - 0.36, label, color=lab_c, fontsize=FS["label"],
                fontweight="bold", va="center", ha="left", zorder=4)
        ax.text(tx, y + 0.36, value, color=val_c, fontsize=FS["value"],
                fontweight="bold", va="center", ha="left", zorder=4)


def _panel_table(ax, x, y, w, h, title, col_w, header, rows, S,
                 cell_colors=None, txt_colors=None, pill=None, title_fs=None):
    FS = _PANEL_FS
    n = len(rows) + 1
    th = 0.62
    rh = (h - th) / n
    ax.add_patch(FancyBboxPatch(
        (x + 0.2, y - 0.08 + 0.2), w - 0.4, h - 0.4,
        boxstyle="round,pad=0.2,rounding_size=0.2",
        fc=S["shadow"], ec="none", alpha=S["shadow_a"], zorder=1))
    _panel_rbox(ax, x, y, w, h, S["card"], S["card_edge"], S["card_lw"], r=0.18, z=2)
    _panel_grad_box(ax, x + 0.07, y + h - th - 0.07, w - 0.14, th, S["tbl1"], S["tbl2"],
                    r=0.14, z=3)
    ax.text(x + 0.45, y + h - th / 2 - 0.07, title, color="#FFFFFF",
            fontsize=title_fs or FS["tbl_title"], fontweight="bold",
            ha="left", va="center", zorder=5)
    if pill:
        pw = 0.22 * len(pill) + 0.55
        px = x + w - 0.22 - pw
        _panel_rbox(ax, px, y + h - th + 0.05, pw, th - 0.24, S["green"], S["green"],
                    1.0, r=0.14, z=5)
        ax.text(px + pw / 2, y + h - th / 2 - 0.07, pill, color="#FFFFFF",
                fontsize=FS["pill"], fontweight="bold", ha="center", va="center", zorder=6)

    cw = _np.array(col_w, float)
    cw = cw / cw.sum() * (w - 0.14)
    xs = x + 0.07 + _np.concatenate([[0], _np.cumsum(cw)])
    top = y + h - th - 0.07

    ax.add_patch(Rectangle((x + 0.07, top - rh), w - 0.14, rh,
                           fc=S["tbl_head_bg"], ec="none", zorder=3))
    for j, t in enumerate(header):
        ax.text((xs[j] + xs[j + 1]) / 2, top - rh / 2, t, color=S["tbl_head_txt"],
                fontsize=FS["tbl_head"], fontweight="bold",
                ha="center", va="center", zorder=4)
    for i, row in enumerate(rows):
        ry = top - rh * (i + 2)
        ax.add_patch(Rectangle((x + 0.07, ry), w - 0.14, rh,
                               fc=S["row_a"] if i % 2 == 0 else S["row_b"],
                               ec="none", zorder=3))
        for j, t in enumerate(row):
            fc_ = (cell_colors or {}).get((i, j))
            if fc_:
                _panel_rbox(ax, xs[j] + 0.07, ry + 0.07, xs[j + 1] - xs[j] - 0.14, rh - 0.14,
                            fc_, S["green_edge"], 1.2, r=0.10, z=3.5)
            col = (txt_colors or {}).get((i, j), S["value"])
            ax.text((xs[j] + xs[j + 1]) / 2, ry + rh / 2, t, color=col,
                    fontsize=FS["tbl_cell"], fontweight="bold",
                    ha="center", va="center", zorder=4)
    for k in range(1, n + 1):
        gy = top - rh * k
        ax.add_line(Line2D([x + 0.07, x + w - 0.07], [gy, gy],
                           color=S["grid"], lw=0.9, zorder=4.2))
    for gx in xs[1:-1]:
        ax.add_line(Line2D([gx, gx], [top - rh * n, top],
                           color=S["grid"], lw=0.9, zorder=4.2))


def _panel_display_cat(cat: str) -> str:
    if not cat or str(cat).strip() in {"", "—", "-", "Unknown"}:
        return "—"
    low = str(cat).strip().lower()
    if low in {"s", "sensitive", "susceptible"}:
        return "Sensitive"
    if low in {"i", "intermediate"}:
        return "Intermediate"
    if low in {"r", "resistant"}:
        return "Resistant"
    if low in {"ns", "nonsusceptible", "non-susceptible", "non susceptible"}:
        return "Nonsusceptible"
    if low in {"in range", "in-range"}:
        return "In Range"
    if low in {"out of range", "out-of-range"}:
        return "Out of Range"
    return str(cat).strip()


def build_panel_data_from_record(
    rec: PlateRecord,
    comparison_row: Optional[ComparisonRow] = None,
) -> dict:
    """Map PlateRecord + ComparisonRow → panel DATA dict."""
    abx = rec.antibiotic or "Unknown"
    isolate = strip_junk_suffixes(rec.isolate) or rec.isolate
    mic = (rec.mic_value or "").strip() or "—"
    interp = _panel_display_cat(rec.category)
    cat_upper = interp.upper() if interp not in {"—", "Unknown"} else "UNKNOWN"

    def _mc(m_mic, m_cat, fb_mic="", fb_cat=""):
        m = (m_mic or fb_mic or "").strip() or "—"
        c = _panel_display_cat(m_cat or fb_cat)
        return m, c

    if comparison_row is not None:
        est_m, est_c = _mc(comparison_row.est_mic, comparison_row.est_cat, mic, rec.category)
        ad_m, ad_c = _mc(comparison_row.ad_mic, comparison_row.ad_cat)
        dd_m, dd_c = _mc("", comparison_row.dd_cat)
        wgs_m, wgs_c = _mc("", comparison_row.wgs_cat)
        mcf = (comparison_row.mcfarland or rec.mcfarland or "").strip() or "—"
        population = (comparison_row.population or "").strip() or "—"
        coll_time = (comparison_row.study_time or "").strip() or "—"
        coll_site = (comparison_row.place or "").strip() or "—"
        specimen = (comparison_row.specimen_type or "").strip() or "—"
        est_vs_ad = _norm_vs_label(
            comparison_row.est_vs_ad,
            _pair_agree(comparison_row.est_cat, comparison_row.ad_cat),
        )
    else:
        est_m, est_c = mic, interp
        ad_m = ad_c = dd_m = dd_c = wgs_m = wgs_c = "—"
        mcf = (rec.mcfarland or "").strip() or "—"
        population = coll_time = coll_site = specimen = "—"
        est_vs_ad = "—"

    methods = [
        ("EST", est_m, est_c),
        ("AD", ad_m, ad_c),
        ("DD", dd_m, dd_c),
        ("WGS", wgs_m, wgs_c),
    ]
    agree_pairs = set()
    if est_vs_ad == "Agree":
        agree_pairs = {("EST", "AD"), ("AD", "EST")}
    mic_disp = mic if mic != "—" else est_m
    return {
        "drug": abx.upper(),
        "subtitle": "Phenotypic Susceptibility Profile",
        "isolate": isolate,
        "category": cat_upper if cat_upper != "UNKNOWN" else (est_c.upper() if est_c != "—" else "UNKNOWN"),
        "mic": mic_disp,
        "mic_unit": "µg/mL",
        "mcfarland": mcf,
        "population": population,
        "coll_time": coll_time,
        "coll_site": coll_site,
        "specimen": specimen,
        "methods": methods,
        "agree_pairs": agree_pairs,
        "antibiotic": abx,
    }


def build_radial_panel(
    image_path: Path,
    style: str,
    data: dict,
    out_path: Path,
    dpi: int = 160,
) -> Path:
    """
    PNG preview of Style2 / Style3 (for folder output).
    no E-TEST strip caption; MIC card value-only; equal left/right gaps.
    """
    if not HAS_MATPLOTLIB:
        raise RuntimeError("matplotlib + numpy required for Style2/Style3 panels")

    d = dict(data)
    S = _PANEL_STYLES[style]
    FS = _PANEL_FS

    fig = plt.figure(figsize=(16, 9), dpi=dpi)
    fig.patch.set_facecolor(S["bg1"])
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 9)
    ax.set_aspect("equal")
    ax.axis("off")

    _panel_bg_gradient(ax, S)
    rng = _np.random.default_rng(7)
    ax.scatter(
        rng.uniform(0, 16, 220), rng.uniform(0, 9, 220),
        s=rng.uniform(1, 8, 220), color=S["tick"], alpha=0.18, zorder=0,
    )

    M = 0.22
    HEAD_Y, HEAD_H = 7.82, 0.98
    TBL_Y, TBL_H = 0.22, 2.95
    BAND_TOP, BAND_BOT = HEAD_Y - 0.14, TBL_Y + TBL_H + 0.14
    CX, CY, R = 8.0, (BAND_TOP + BAND_BOT) / 2, 1.92

    # header
    _panel_grad_box(ax, M, HEAD_Y, 16 - 2 * M, HEAD_H, S["head1"], S["head2"], r=0.24, z=3)
    ax.add_patch(Circle((M + 0.62, HEAD_Y + HEAD_H / 2), 0.33,
                        fc="#FFFFFF", ec="none", alpha=0.16, zorder=4))
    _panel_icon(ax, "flask", M + 0.62, HEAD_Y + HEAD_H / 2, 0.36, "#FFFFFF", z=5)
    ax.text(M + 1.20, HEAD_Y + 0.60, d["drug"], color=S["title"], fontsize=FS["title"],
            fontweight="bold", va="center", ha="left", zorder=5)
    ax.text(
        M + 1.23, HEAD_Y + 0.22,
        f"Isolate {d['isolate']}   |   {d['subtitle']}",
        color=S["subtitle"], fontsize=FS["subtitle"], va="center", ha="left", zorder=5,
    )
    bw, bh = 3.6, 0.72
    bx, by = 16 - M - 0.32 - bw, HEAD_Y + (HEAD_H - bh) / 2
    ax.add_patch(FancyBboxPatch(
        (bx + 0.24, by + 0.24), bw - 0.48, bh - 0.48,
        boxstyle="round,pad=0.24,rounding_size=0.24",
        fc="#000000", ec="none", alpha=0.18, zorder=4))
    _panel_rbox(ax, bx, by, bw, bh, S["green"], "#FFFFFF", 1.6, r=0.24, z=5)
    ax.add_patch(Circle((bx + 0.50, by + bh / 2), 0.21, fc="#FFFFFF", ec="none", zorder=6))
    ax.text(bx + 0.50, by + bh / 2 - 0.01, "✓", color=S["green"], fontsize=14,
            fontweight="bold", ha="center", va="center", zorder=7)
    ax.text(bx + bw / 2 + 0.30, by + bh / 2, d["category"], color="#FFFFFF",
            fontsize=FS["badge"], fontweight="bold", ha="center", va="center", zorder=6)

    # plate — NO E-TEST strip caption under the plate
    _panel_circular_plate(ax, str(image_path), CX, CY, R, S)

    # callouts — EQUAL gaps: 3 left slots + 3 right slots of equal height
    W = 4.75
    LX, RX = M, 16 - M - W
    gap = 0.13
    band = BAND_TOP - BAND_BOT
    # 3 equal rows on each side (MIC is taller = 2 slots merged conceptually via larger h)
    # Use same 3-row geometry both sides for visual balance
    n_slots = 3
    h_slot = (band - (n_slots - 1) * gap) / n_slots
    # Left: MIC (2× height), McF, Population  → rebalance as hero + 2
    h_hero = h_slot * 1.55
    h_small = (band - h_hero - 2 * gap) / 2
    left = [
        (BAND_TOP - h_hero, h_hero, f"MIC ({d['mic_unit']})", d["mic"], "flask", True),
        (BAND_TOP - h_hero - gap - h_small, h_small, "McFarland standard", d["mcfarland"], "drop", False),
        (BAND_BOT, h_small, "Population", d["population"], "people", False),
    ]
    # Right: 4 fields with SAME gap as left small cards
    right = [
        ("Isolate ID", d["isolate"], "id"),
        ("Collection time", d["coll_time"], "calendar"),
        ("Collection site", d["coll_site"], "pin"),
        ("Specimen type", d["specimen"], "swab"),
    ]
    # Match left small-card height for right cards so gaps feel identical
    h_r = h_small
    # If 4 cards with h_small don't fit, scale to fit band with same gap
    need = 4 * h_r + 3 * gap
    if need > band:
        h_r = (band - 3 * gap) / 4

    for y, h, lab, val, ic, hero in left:
        _panel_bubble(ax, LX, y, W, h, lab, val, S, ic=ic, side="left", hero=hero)
        _panel_leader(ax, CX, CY, R, LX + W, y + h / 2, S)
    for i, (lab, val, ic) in enumerate(right):
        y = BAND_TOP - h_r - i * (h_r + gap)
        _panel_bubble(ax, RX, y, W, h_r, lab, val, S, ic=ic, side="right")
        _panel_leader(ax, CX, CY, R, RX, y + h_r / 2, S)

    # tables
    tw = (16 - 2 * M - 0.55) / 2
    txt_col = {}
    for i, (_, _, cat) in enumerate(d["methods"]):
        c = (cat or "").lower()
        if c.startswith("sens") or c.startswith("in range"):
            txt_col[(i, 2)] = S["green"]
        elif c.startswith("res") or c.startswith("nonsus") or c.startswith("out"):
            txt_col[(i, 2)] = "#E0483C"
    _panel_table(
        ax, M, TBL_Y, tw, TBL_H, "METHOD_INTERPRETATION",
        [0.26, 0.32, 0.42],
        ["Method", f"MIC ({d['mic_unit']})", "Category"],
        [list(m) for m in d["methods"]], S, txt_colors=txt_col,
    )

    labels = [m[0] for m in d["methods"]]
    mrows, cellc, tcol = [], {}, {}
    for i, r_ in enumerate(labels):
        row = [r_]
        for j, c_ in enumerate(labels):
            if (r_, c_) in d.get("agree_pairs", set()):
                row.append("✓")
                cellc[(i, j + 1)] = S["hit_bg"]
                tcol[(i, j + 1)] = S["hit_txt"]
            else:
                row.append("—")
        mrows.append(row)
    pill = None
    if d.get("agree_pairs"):
        pair = sorted({tuple(sorted(p)) for p in d["agree_pairs"]})[0]
        pill = f"{pair[0]} ↔ {pair[1]}"
    _panel_table(
        ax, M + tw + 0.55, TBL_Y, tw, TBL_H, "METHOD AGREEMENT MATRIX",
        [0.20] * (len(labels) + 1), [""] + labels, mrows, S,
        cell_colors=cellc, txt_colors=tcol, pill=pill, title_fs=15,
    )

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out_path), dpi=dpi, facecolor=S["bg1"])
    plt.close(fig)
    return out_path
