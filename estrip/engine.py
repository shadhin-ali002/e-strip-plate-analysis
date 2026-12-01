"""Engine routines."""
from __future__ import annotations

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from .inputs import (
    AD_CAT,
    AD_MIC,
    ALIASES,
    ANTIBIOTIC_ORDER,
    ANTIBIOTIC_SHORT,
    Audit,
    DD_CAT,
    EST_CAT,
    EST_MCF,
    Phenotypes,
    QC,
    ROUNDED,
    WGS_CAT,
    canonical,
    csv_write,
    dataclass,
    defaultdict,
    load_aliases,
    logging,
    math,
    re,
    read_master,
)
from .photo_index import (
    Dict,
    List,
    Optional,
    Path,
    Tuple,
    extract_label_parts,
    parse_isolate_folder_name,
    strip_junk_suffixes,
)
from .crop_and_orient import (
    IMAGE_TYPE_CIRCULAR_PNG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
    IMAGE_TYPE_RAW_JPG,
    ImageDraw,
    ImageFont,
    PILImage,
    PlateRecord,
    est_crop,
    safe_name,
)

from matplotlib.patches import Rectangle, Polygon, FancyBboxPatch, Wedge, Circle

from matplotlib.lines import Line2D

from matplotlib.colors import to_rgb

import numpy as _np

HAS_MATPLOTLIB = True

import tempfile

from pptx import Presentation

from pptx.dml.color import RGBColor

from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from pptx.util import Inches, Pt, Emu

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.shared import Inches as DocxInches, Pt as DocxPt, Cm, RGBColor as DocxRGB
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

FOLDER_MIC_PLATE_INFO = "NG_MIC_Plate_Info"   # circular plate + Isolate/Abx/McF/MIC + icons

INFOGRAPHIC_ROOT_NAME = "NG_MIC_Info_Labeled"

INFOGRAPHIC_STYLE2_FOLDER = "Style2_CleanModern_PNG"

INFOGRAPHIC_STYLE3_FOLDER = "Style3_DarkTheme_PNG"

INFOGRAPHIC_STYLE2_PPTX_NAME = "NG_MIC_Info_Labeled_Style2_CleanModern"

INFOGRAPHIC_STYLE3_PPTX_NAME = "NG_MIC_Info_Labeled_Style3_DarkTheme"

IMAGE_TYPE_ORDER = [
    IMAGE_TYPE_RAW_JPG,
    IMAGE_TYPE_CIRCULAR_WHITE_JPG,
    IMAGE_TYPE_CIRCULAR_PNG,
]

IMAGE_TYPE_TITLES = {
    IMAGE_TYPE_RAW_JPG: "1. Raw Cropped & Perfectly Aligned Labeled JPGs",
    IMAGE_TYPE_CIRCULAR_WHITE_JPG: "2. Circular Plate – White Background Labeled JPGs",
    IMAGE_TYPE_CIRCULAR_PNG: "3. Circular Plate – Transparent (No Background) PNGs",
}

VALID_EXTENSIONS = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"}

FONT_NAME = "Calibri"

FONT_BODY = 16

FONT_HEADING = 28

FONT_LABEL = 12

_PPTX_TEMP_FILES: List[str] = []

ANTIBIOTIC_COLORS = {
    "Spectinomycin":  RGBColor(0x00, 0x7A, 0xCC),
    "Penicillin G":   RGBColor(0xC0, 0x39, 0x2B),
    "Ciprofloxacin":  RGBColor(0x16, 0xA0, 0x85),
    "Azithromycin":   RGBColor(0x8E, 0x44, 0xAD),
    "Tetracycline":   RGBColor(0xE6, 0x7E, 0x22),
    "Ceftriaxone":    RGBColor(0x27, 0xAE, 0x60),
    "Cefixime":       RGBColor(0x29, 0x80, 0xB9),
    "Cefepime":       RGBColor(0xD3, 0x54, 0x00),
}

CATEGORY_COLORS = {
    "Sensitive":       RGBColor(0x27, 0xAE, 0x60),
    "Intermediate":    RGBColor(0xF3, 0x9C, 0x12),
    "Resistant":       RGBColor(0xC0, 0x39, 0x2B),
    "Nonsusceptible":  RGBColor(0xC0, 0x39, 0x2B),  # NS (susceptible-only agents)
    "In Range":        RGBColor(0x27, 0xAE, 0x60),
    "Out of Range":    RGBColor(0xC0, 0x39, 0x2B),
    "Unknown":         RGBColor(0x7F, 0x8C, 0x8D),
}

BREAKPOINTS_DISPLAY = []

@dataclass
class ComparisonRow:
    isolate: str
    mcfarland: str = ""
    population: str = ""
    study_time: str = ""
    place: str = ""
    specimen_type: str = ""
    est_mic: str = ""
    est_cat: str = ""
    dd_cat: str = ""
    ad_mic: str = ""
    ad_cat: str = ""
    wgs_cat: str = ""
    est_vs_dd: str = ""
    est_vs_ad: str = ""
    ad_vs_dd: str = ""
    est_vs_wgs: str = ""
    dd_vs_wgs: str = ""
    ad_vs_wgs: str = ""

def extract_date_key_from_path(path: Path) -> Tuple[int, float]:
    """
    rank images by date so the latest wins when duplicates share isolate×abx.

    Returns (date_yyyymmdd_int, mtime) where a higher tuple is preferred.
    Filename dates supported (token in stem, after stripping _circ etc.):
      DDMMYYYY  e.g. 15012000 → 2000-01-15
      YYYYMMDD  e.g. 20000115
      DDMMYY    e.g. 150100  → 2000-01-15 (assume 20xx)
    If no date token is found, date_int = 0 and mtime is used as tie-breaker.
    """
    stem = path.stem.strip()
    stem = re.sub(
        r"(?i)[_\-\s]*(circ|circular|onlyplate|only_plate|whitebg|white_bg|transparent|raw|aligned|cropped)$",
        "",
        stem,
    )
    best_date = 0
    for tok in re.split(r"[_\-\s]+", stem):
        if not tok.isdigit():
            continue
        d = 0
        if len(tok) == 8:
            # try DDMMYYYY then YYYYMMDD
            dd, mm, yyyy = int(tok[0:2]), int(tok[2:4]), int(tok[4:8])
            if 1 <= dd <= 31 and 1 <= mm <= 12 and 1990 <= yyyy <= 2099:
                d = yyyy * 10000 + mm * 100 + dd
            else:
                yyyy, mm, dd = int(tok[0:4]), int(tok[4:6]), int(tok[6:8])
                if 1990 <= yyyy <= 2099 and 1 <= mm <= 12 and 1 <= dd <= 31:
                    d = yyyy * 10000 + mm * 100 + dd
        elif len(tok) == 6:
            dd, mm, yy = int(tok[0:2]), int(tok[2:4]), int(tok[4:6])
            if 1 <= dd <= 31 and 1 <= mm <= 12:
                d = (2000 + yy) * 10000 + mm * 100 + dd
        if d > best_date:
            best_date = d
    try:
        mtime = path.stat().st_mtime
    except OSError:
        mtime = 0.0
    return best_date, mtime

def normalize_isolate(s):
    return canonical(s)

def match_isolate_key(s):
    return canonical(s)

def base_isolate_key(s):
    return canonical(s)

def display_isolate_label(rec: "PlateRecord") -> str:
    """Clean IsolateID_ABX short label for slides / DOCX captions."""
    iso = strip_junk_suffixes(rec.isolate) or rec.isolate
    short = ANTIBIOTIC_SHORT.get(rec.antibiotic, "")
    if short:
        return f"{iso}_{short}"
    return iso

def natural_isolate_sort_key(isolate: str):
    group = 0 if is_atcc_qc(isolate) else 1
    parts = re.split(r"(\d+)", str(isolate).strip())
    key = []
    for p in parts:
        if p.isdigit():
            key.append((1, int(p)))
        else:
            key.append((0, p.upper()))
    return (group, key)

def is_atcc_qc(isolate):
    return canonical(isolate) == QC

def find_circular_siblings(image_path: Path) -> Tuple[Optional[Path], Optional[Path]]:
    parent = image_path.parent
    stem = image_path.stem
    # strip trailing style tags so we always search from the base stem
    base = re.sub(
        r"(?i)[_\-]*(circ|circular|onlyplate|only_plate|whitebg|white_bg|transparent)$",
        "",
        stem,
    ).strip("_-")

    def _search(folder: Path) -> Tuple[Optional[Path], Optional[Path]]:
        white = None
        png = None
        for cand in (
            folder / f"{base}_circ.jpg",
            folder / f"{base}_circ.jpeg",
            folder / f"{base}_circular.jpg",
            folder / f"{base}_circular.jpeg",
            folder / f"{base}_circ_white.jpg",
            folder / f"{base}_WhiteBG.jpg",
        ):
            if cand.exists():
                white = cand
                break
        for cand in (
            folder / f"{base}_circ.png",
            folder / f"{base}_circular.png",
            folder / f"{base}_circ_transparent.png",
            folder / f"{base}_transparent.png",
        ):
            if cand.exists():
                png = cand
                break
        # Fuzzy: any file whose stem starts with base and contains circ/circular
        if white is None or png is None:
            try:
                for f in folder.iterdir():
                    if not f.is_file() or f.suffix.lower() not in VALID_EXTENSIONS:
                        continue
                    s = f.stem.lower()
                    if not s.startswith(base.lower()):
                        continue
                    if "circ" not in s and "circular" not in s:
                        continue
                    if white is None and f.suffix.lower() in {".jpg", ".jpeg"}:
                        white = f
                    if png is None and f.suffix.lower() == ".png":
                        png = f
            except OSError:
                pass
        return white, png

    white, png = _search(parent)
    if (white is None or png is None) and parent.parent.is_dir():
        w2, p2 = _search(parent.parent)
        white = white or w2
        png = png or p2
    return white, png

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
    except Exception as e:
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
        iso_l = str(r.isolate).strip().lower()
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

def build_comparison_index(comparison: Dict[str, List[ComparisonRow]]) -> Dict[Tuple[str, str], ComparisonRow]:
    """Index comparison rows by match / base / normalized isolate ID + antibiotic."""
    idx = {}
    for abx, rows in comparison.items():
        for row in rows:
            idx[(match_isolate_key(row.isolate), abx)] = row
            idx[(normalize_isolate(row.isolate), abx)] = row
            idx[(base_isolate_key(row.isolate), abx)] = row
    return idx

def get_comparison_row(rec, idx):
    return idx.get((canonical(rec.isolate), rec.antibiotic))

def _pair_agree(a: str, b: str) -> str:
    """Return Agree / Not_Agree / — from two category strings."""
    a = (a or "").strip()
    b = (b or "").strip()
    if not a or not b or a in {"—", "-", "Unknown"} or b in {"—", "-", "Unknown"}:
        return "—"
    return "Agree" if a.lower() == b.lower() else "Not_Agree"

def _is_match_stat_row(isolate: str) -> bool:
    """True for Excel footer rows: Match (n), Match (%), Not_Match (n), Not_Match (%)."""
    if not isolate:
        return False
    s = re.sub(r"[\s_\-]+", "", str(isolate).strip().lower())
    if "match" not in s:
        return False
    # Match (n) / Match (%) / Not_Match (n) / Not_Match (%)
    return bool(
        re.search(r"(not)?match(\(?n\)?|\(%\)|pct|percent|%)$", s)
        or re.match(r"^(not)?match(\(?n\)?|\(%\)|n|pct|percent)?$", s)
    )

def _is_junk_comparison_row(isolate: str) -> bool:
    """True for non-isolate metric / summary labels that must never appear as data rows.

    Excel comparison sheets sometimes leave footer labels in the Isolate column, e.g.:
      ADVSDD, ADVSWGS, ESTVSAD, ESTVSAD(NUMERICAL), ESTVSDD, ESTVSWGS,
      DDVSWGS, COMPARISON, Median AD, Summary, Total, n=, Valid pairs only
    Keep only real isolate IDs + Match/Not_Match statistic footers.
    """
    if not isolate:
        return True
    raw = str(isolate).strip()
    if not raw:
        return True
    # Keep Match / Not_Match footers
    if _is_match_stat_row(raw):
        return False
    low = raw.lower().strip()
    compact = re.sub(r"[\s_\-]+", "", low)
    # Explicit metric / comparison labels
    junk_exact = {
        "comparison", "summary", "total", "n", "n=", "median", "medianad",
        "medianest", "mediandd", "medianwgs", "validpairsonly", "validpairs",
        "advsdd", "advswgs", "ddvswgs", "estvsad", "estvsad(numerical)",
        "estvsdd", "estvswgs", "advsdd", "ddvsad",
    }
    if compact in junk_exact:
        return True
    if compact.startswith(("estvs", "advs", "ddvs", "wgsvs")):
        return True
    if compact.startswith("median"):
        return True
    if low.startswith(("summary", "total", "n =", "n=", "valid pairs", "comparison")):
        return True
    if "numerical" in compact and "vs" in compact:
        return True
    # Pure punctuation / slash placeholders
    if re.fullmatch(r"[/\\|\-—–.\s]+", raw):
        return True
    return False

def _match_stat_sort_key(isolate: str) -> int:
    """Preferred order: Match (n)=0, Match (%)=1, Not_Match (n)=2, Not_Match (%)=3."""
    s = re.sub(r"[\s_\-]+", "", str(isolate).strip().lower())
    is_pct = ("(%)" in s) or s.endswith("%") or ("pct" in s) or ("percent" in s)
    is_not = s.startswith("not")
    if is_not and is_pct:
        return 3
    if is_not:
        return 2
    if is_pct:
        return 1
    return 0

def _norm_vs_label(val: str, fallback: str = "—") -> str:
    """Normalize workbook vs-cell text to Agree / Not_Agree / — for isolate rows.

    Numeric counts and percentages (Match / Not_Match footer cells) are left unchanged.
    do not map 0/1 → Not_Agree/Agree (that broke Not_Match (n) rows).
    """
    if val is None:
        return fallback
    s = str(val).strip()
    if not s or s in {"—", "-", "n/a", "NA", "nan"}:
        return fallback
    # Pure numbers / percentages → keep as-is
    if re.fullmatch(r"[<>≤≥]?=?\s*\d+(\.\d+)?\s*%?", s.replace(",", ".")):
        return s
    low = s.lower().replace(" ", "").replace("_", "")
    if low in {"agree", "yes", "y", "concordant", "same", "true"}:
        return "Agree"
    if low in {"disagree", "notagree", "notmatch", "nomatch", "no", "discordant", "mismatch", "different", "false"}:
        return "Not_Agree"
    if low == "match":
        return "Agree"
    if len(s) <= 12:
        return s
    return fallback

def _cat_abbrev(cat: str) -> str:
    """Map full category names to S / I / R / NS for compact tables."""
    if cat is None:
        return "—"
    s = str(cat).strip()
    if not s or s in {"—", "-", "Unknown", "unknown"}:
        return "—"
    low = s.lower().replace(" ", "").replace("-", "").replace("_", "")
    if low in {"s", "sensitive", "susceptible"}:
        return "S"
    if low in {"i", "intermediate"}:
        return "I"
    if low in {"r", "resistant"}:
        return "R"
    if low in {"ns", "nonsusceptible", "nonsusceptible"}:
        return "NS"
    if low in {"inrange", "withinrange", "pass"}:
        return "In Range"
    if low in {"outofrange", "fail"}:
        return "Out of Range"
    return s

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
    return Path(__file__).resolve().parent / 'Basic_Info_Icons'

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

def _group_records_by_iso_abx(
    records: List[PlateRecord],
) -> Tuple[
    Dict[Tuple[str, str], Dict[str, PlateRecord]],
    Dict[Tuple[str, str], str],
]:
    """Group records by (base isolate, antibiotic) → image_type map + display names."""
    groups: Dict[Tuple[str, str], Dict[str, PlateRecord]] = defaultdict(dict)
    display_iso: Dict[Tuple[str, str], str] = {}
    for r in records:
        key = (base_isolate_key(r.isolate), r.antibiotic)
        prev = display_iso.get(key)
        if prev is None or len(r.isolate) < len(prev):
            display_iso[key] = r.isolate
        groups[key][r.image_type] = r
    return groups, display_iso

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
            iso_l = str(r.isolate).strip().lower()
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
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import inch, mm
        from reportlab.lib import colors
        from reportlab.platypus import (
            SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
            Image as RLImage, PageBreak, KeepTogether,
        )
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_CENTER, TA_LEFT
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
            iso_l = str(r.isolate).strip().lower()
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
                "Isolate", "McF", f"EST_{short}", f"EST", f"DD", f"AD_{short}", f"AD",
                f"WGS", "E_vs_DD", "E_vs_AD", "AD_vs_DD",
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
    badge = _add_rounded_rect(slide, 10.55, 0.22, 2.35, 0.55, _hex_to_rgb(S["green"]))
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
        sh = _add_rounded_rect(slide, x, y, w, h, fill, edge if not hero else None)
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
        pill = _add_rounded_rect(slide, 10.55, 4.78, 2.35, 0.32, _hex_to_rgb(S["green"]))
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

def category(value):
    return {"s":"S","sensitive":"S","susceptible":"S","i":"I","intermediate":"I","r":"R","resistant":"R"}.get(str(value).strip().lower())
