"""Plate image with an isolate / MIC information panel."""
from __future__ import annotations

from pathlib import Path
from typing import Optional, Tuple

from PIL import Image as PILImage
from PIL import ImageDraw, ImageFont

from ng_estrip.core.constants import (
    ANTIBIOTIC_SHORT,
)

_INFO_FONT_SIZE = 18
_INFO_FONT_CANDIDATES = (
    "Gill Sans MT.ttf",
    "GillSansMT.ttf",
    "GIL_____.TTF",
    "gillsansmt.ttf",
    "C:/Windows/Fonts/gill sans mt.ttf",
    "C:/Windows/Fonts/GIL_____.TTF",
    "C:/Windows/Fonts/calibri.ttf",
    "arial.ttf",
    "Arial.ttf",
    "DejaVuSans.ttf",
    "DejaVuSans-Bold.ttf",
)


def _info_get_font(size: int = _INFO_FONT_SIZE, bold: bool = False):
    """Gill Sans MT preferred; fall back to Calibri / Arial / DejaVu."""
    candidates = list(_INFO_FONT_CANDIDATES)
    if bold:
        candidates = [
            "Gill Sans MT Bold.ttf",
            "GillSansMT-Bold.ttf",
            "GILB____.TTF",
            "C:/Windows/Fonts/gill sans mt bold.ttf",
            "C:/Windows/Fonts/calibrib.ttf",
            "arialbd.ttf",
            "Arial Bold.ttf",
            "DejaVuSans-Bold.ttf",
        ] + candidates
    for name in candidates:
        try:
            return ImageFont.truetype(name, size)
        except (OSError, IOError):
            continue
    return ImageFont.load_default()


def _info_load_icon(icons_dir: Optional[Path], icon_name: str, size: int = 48) -> Optional["PILImage.Image"]:
    if icons_dir is None:
        return None
    try:
        p = Path(icons_dir) / icon_name
        if not p.is_file():
            return None
        im = PILImage.open(p).convert("RGBA")
        im = im.resize((size, size), PILImage.LANCZOS)
        return im
    except Exception:
        return None


def _info_draw_rounded_rect(draw, xy, radius, fill, outline=None, width=1):
    """Pillow rounded rectangle helper (compatible across versions)."""
    x0, y0, x1, y1 = xy
    try:
        draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)
    except Exception:
        draw.rectangle(xy, fill=fill, outline=outline, width=width)


def compose_ng_mic_plate_info_image(
    plate_path: Path,
    isolate: str,
    antibiotic: str,
    mcfarland: str,
    mic_value: str,
    category: str = "",
    icons_dir: Optional[Path] = None,
    out_size: Tuple[int, int] = (1600, 900),
) -> "PILImage.Image":
    """
    Build a thesis-ready composite:
      left  – circular plate (from transparent PNG or any plate image)
      right – 4 info cards (Isolate, Antibiotic, McFarland, MIC)
    Font: Gill Sans MT 18 pt. Soft modern card design.
    """
    W, H = out_size
    # background gradient-ish solid
    canvas = PILImage.new("RGB", (W, H), (247, 250, 253))
    draw = ImageDraw.Draw(canvas)

    # header bar
    header_h = 78
    draw.rectangle([0, 0, W, header_h], fill=(26, 82, 122))
    font_h = _info_get_font(20, bold=True)
    font_18 = _info_get_font(18, bold=False)
    font_18b = _info_get_font(18, bold=True)
    font_14 = _info_get_font(14, bold=False)

    short = ANTIBIOTIC_SHORT.get(antibiotic, (antibiotic or "")[:3].upper())
    title = f"{isolate}  ·  {antibiotic} ({short})"
    draw.text((28, 24), title, font=font_h, fill=(255, 255, 255))

    # category badge
    cat = (category or "").strip() or "Unknown"
    cat_rgb = {
        "Sensitive": (39, 174, 96),
        "Intermediate": (243, 156, 18),
        "Resistant": (192, 57, 43),
        "Nonsusceptible": (192, 57, 43),
        "In Range": (39, 174, 96),
        "Out of Range": (192, 57, 43),
    }.get(cat, (127, 140, 141))
    badge_w, badge_h = 200, 44
    bx0, by0 = W - badge_w - 24, (header_h - badge_h) // 2
    _info_draw_rounded_rect(draw, (bx0, by0, bx0 + badge_w, by0 + badge_h), 12, cat_rgb)
    # center badge text
    try:
        bbox = draw.textbbox((0, 0), cat, font=font_18b)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    except Exception:
        tw, th = len(cat) * 10, 18
    draw.text((bx0 + (badge_w - tw) // 2, by0 + (badge_h - th) // 2 - 1), cat, font=font_18b, fill=(255, 255, 255))

    # --- plate area (left) ---
    plate_box = 720
    px0, py0 = 40, header_h + 40
    # soft ring
    ring = 14
    try:
        draw.ellipse(
            [px0 - ring, py0 - ring, px0 + plate_box + ring, py0 + plate_box + ring],
            fill=(214, 230, 240),
        )
        draw.ellipse(
            [px0 - 4, py0 - 4, px0 + plate_box + 4, py0 + plate_box + 4],
            fill=(26, 82, 122),
        )
    except Exception:
        pass

    # load + square-crop plate
    try:
        plate = PILImage.open(plate_path)
        if plate.mode not in ("RGBA", "RGB"):
            plate = plate.convert("RGBA")
        w0, h0 = plate.size
        s = min(w0, h0)
        plate = plate.crop(((w0 - s) // 2, (h0 - s) // 2, (w0 + s) // 2, (h0 + s) // 2))
        plate = plate.resize((plate_box, plate_box), PILImage.LANCZOS)
        # circular mask
        mask = PILImage.new("L", (plate_box, plate_box), 0)
        ImageDraw.Draw(mask).ellipse([0, 0, plate_box, plate_box], fill=255)
        if plate.mode != "RGBA":
            plate = plate.convert("RGBA")
        # paste onto white disc first for non-transparent sources
        disc = PILImage.new("RGBA", (plate_box, plate_box), (255, 255, 255, 255))
        disc.paste(plate, (0, 0), mask if plate.mode == "RGBA" else mask)
        # re-apply circle
        out_plate = PILImage.new("RGBA", (plate_box, plate_box), (0, 0, 0, 0))
        out_plate.paste(disc, (0, 0), mask)
        canvas.paste(out_plate, (px0, py0), out_plate)
    except Exception:
        draw.ellipse([px0, py0, px0 + plate_box, py0 + plate_box], fill=(230, 235, 240))
        draw.text((px0 + 80, py0 + plate_box // 2), f"[plate missing]\n{Path(plate_path).name}", font=font_14, fill=(192, 57, 43))

    # --- info cards (right) ---
    card_x0 = px0 + plate_box + 50
    card_w = W - card_x0 - 36
    card_h = 145
    gap = 18
    top_y = header_h + 36

    fields = [
        ("Isolate ID", str(isolate or "—"), "icon_00.png", (37, 99, 235), "🧪"),
        ("Antibiotic", str(antibiotic or "—"), "icon_04.png", (26, 82, 122), "💊"),
        ("McFarland", str(mcfarland or "—") if str(mcfarland or "").strip() else "—", "icon_01.png", (5, 150, 105), "⚗️"),
        ("Rounded E-strip MIC (µg/mL)", str(mic_value or "—") if str(mic_value or "").strip() else "—", "icon_02.png", (124, 58, 237), "💉"),
    ]

    for i, (label, value, icon_name, accent, glyph) in enumerate(fields):
        y = top_y + i * (card_h + gap)
        # card shadow
        _info_draw_rounded_rect(
            draw, (card_x0 + 4, y + 4, card_x0 + card_w + 4, y + card_h + 4), 16, (220, 230, 238)
        )
        # card body
        _info_draw_rounded_rect(
            draw, (card_x0, y, card_x0 + card_w, y + card_h), 16, (255, 255, 255), outline=(189, 215, 235), width=2
        )
        # left accent bar
        draw.rectangle([card_x0, y + 12, card_x0 + 10, y + card_h - 12], fill=accent)

        # icon circle
        ic_cx, ic_cy = card_x0 + 52, y + card_h // 2
        ir = 28
        draw.ellipse([ic_cx - ir, ic_cy - ir, ic_cx + ir, ic_cy + ir], fill=(*accent, ) if False else accent)
        # lighten icon circle background
        draw.ellipse([ic_cx - ir, ic_cy - ir, ic_cx + ir, ic_cy + ir], fill=(
            min(255, accent[0] + 180), min(255, accent[1] + 180), min(255, accent[2] + 180)
        ))
        icon = _info_load_icon(icons_dir, icon_name, size=36)
        if icon is not None:
            canvas.paste(icon, (ic_cx - 18, ic_cy - 18), icon)
        else:
            # unicode glyph fallback centered
            try:
                gb = draw.textbbox((0, 0), glyph, font=font_18b)
                gw, gh = gb[2] - gb[0], gb[3] - gb[1]
            except Exception:
                gw, gh = 18, 18
            draw.text((ic_cx - gw // 2, ic_cy - gh // 2 - 2), glyph, font=font_18b, fill=accent)

        # label + value (18 pt)
        tx = card_x0 + 100
        draw.text((tx, y + 32), label, font=font_18, fill=(93, 109, 126))
        draw.text((tx, y + 68), value, font=font_18b, fill=(26, 39, 54))

    # footer strip
    draw.rectangle([0, H - 28, W, H], fill=(232, 240, 247))
    draw.text((28, H - 22), "NG_MIC_Plate_Info  ·  Gill Sans MT 18 pt  ·  Circular plate + Isolate · Antibiotic · McFarland · MIC", font=font_14, fill=(100, 120, 140))

    return canvas
