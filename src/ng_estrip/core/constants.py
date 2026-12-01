"""Fixed configuration: antibiotics, workbook fields, folder names and image types."""
from __future__ import annotations

from pptx.dml.color import RGBColor

QC = "ATCC49226"
ANTIBIOTIC_ORDER = [
    "Spectinomycin", "Penicillin G", "Ciprofloxacin", "Azithromycin",
    "Tetracycline", "Ceftriaxone", "Cefixime", "Cefepime",
]


ANTIBIOTIC_SHORT = {
    "Spectinomycin": "SPC",
    "Penicillin G": "PG",
    "Ciprofloxacin": "CIP",
    "Azithromycin": "AZM",
    "Tetracycline": "TET",
    "Ceftriaxone": "CRO",
    "Cefixime": "CFM",
    "Cefepime": "FEP",
}


ORIGINAL, ROUNDED, AD_MIC = MIC_FIELDS = ("E-strip original MIC", "E-strip rounded MIC", "AD MIC")
EST_CAT, AD_CAT, DD_CAT, WGS_CAT = CATEGORIES = (
    "E-strip interpretation", "AD interpretation", "Disk diffusion category", "Recorded WGS prediction")


EST_MCF, AD_MCF = "E-strip McFarland", "AD McFarland"
DATE_FIELDS = ("E-strip applied", "E-strip read", "AD inoculated", "AD read", "E-strip McFarland date", "AD McFarland date")
FOLDER_RAW_ALIGNED = "NG_Raw_Images"          # cropped + strip vertical JPG
FOLDER_RAW_WHITE = "NG_Raw_W_Images"          # circular white-bg JPG
FOLDER_RAW_TRANSPARENT = "NG_Raw_N_Images"    # circular transparent PNG
IMAGE_TYPE_RAW_JPG = "Raw_Cropped_Aligned_JPG"
IMAGE_TYPE_CIRCULAR_WHITE_JPG = "Circular_WhiteBG_JPG"
IMAGE_TYPE_CIRCULAR_PNG = "Circular_Transparent_PNG"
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
