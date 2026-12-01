"""Regenerate tests/fixtures/plate_demo: synthetic plate photos and a matching MIC workbook.

Everything is drawn or invented (fictional `DEMO-*` isolates and the public QC strain ATCC 49226).

    python tests/fixtures/make_plate_demo.py
"""
from __future__ import annotations

import random
import shutil
from pathlib import Path

import openpyxl
from PIL import Image, ImageDraw

OUT = Path(__file__).resolve().parent / "plate_demo"
DRUGS = ["Penicillin G", "Ciprofloxacin", "Azithromycin"]

# folder, file stem, strip angle in degrees from vertical, agar colour
PHOTOS = [
    ("IsolateID_DEMO-A", "DEMO-A_PG_15012000", 0, (152, 120, 94)),
    ("IsolateID_DEMO-A", "DEMO-A_PG_10012000", 0, (140, 110, 90)),      # earlier capture of the same plate
    ("IsolateID_DEMO-A", "DEMO-A_CIP_15012000", 5, (152, 120, 94)),
    ("IsolateID_DEMO-B", "DEMO-B_PG_15012000", -4, (146, 116, 92)),
    ("IsolateID_DEMO-B", "DEMO-B_AZM_15012000", 40, (146, 116, 92)),    # too tilted: reported as uncertain
    ("IsolateID_QC_ATCC49226", "ATCC49226_PG_15012000", 2, (150, 118, 96)),
    ("IsolateID_DEMO-OLD", "DEMO-OLD_CIP_15012000", -2, (148, 119, 95)),  # alias of DEMO-C in aliases.csv
    ("IsolateID_DEMO-X", "DEMO-X_PG_15012000", 0, (150, 120, 90)),      # no workbook record
    ("IsolateID_DEMO-A", "DEMO4_AZM_15012000", 0, (150, 120, 90)),      # folder and filename disagree
    ("Unsorted", "DEMO4_unlabelled", 0, (150, 120, 90)),                # no antibiotic
    ("_NEEDS_REVIEW", "DEMO-C_PG_15012000", 0, (150, 120, 90)),         # ignored folder
    ("IsolateID_DEMO-A", "DEMO-B_CIP_20012000", 0, (150, 120, 90)),     # disagreement, hyphenated ID, newest date
    ("Unsorted", "DEMO-C_AZM_15012000", 0, (150, 120, 90)),             # hyphenated ID from the file name alone
]

ISOLATES = ["ATCC49226", "DEMO-A", "DEMO-B", "DEMO-C", "DEMO4"]
EST = {"Penicillin G": [1, 0.25, 0.5, 1, 0.5], "Ciprofloxacin": [0.004, 2, 0.06, 8, 0.06], "Azithromycin": [0.5, 0.25, 4, 1, 0.5]}
AD = {"Penicillin G": [0.5, 0.25, 1, 1, 0.5], "Ciprofloxacin": [0.004, 4, 0.06, 8, 0.06], "Azithromycin": [0.5, 0.25, 2, 1, 0.5]}
CAT = {"Penicillin G": ["I", "I", "I", "I", "I"], "Ciprofloxacin": ["S", "R", "S", "R", "S"], "Azithromycin": ["S", "S", "NS", "S", "S"]}
ALT = {"Penicillin G": ["I", "I", "R", "I", "I"], "Ciprofloxacin": ["S", "R", "S", "R", "S"], "Azithromycin": ["S", "S", "S", None, "S"]}


def plate(angle, agar, seed, size=420):
    rng = random.Random(seed)
    disc = Image.new("RGB", (size, size), agar)
    draw = ImageDraw.Draw(disc)
    for _ in range(60):
        x, y = rng.randint(60, size - 60), rng.randint(60, size - 60)
        draw.ellipse((x - 3, y - 3, x + 3, y + 3), fill=tuple(c + 40 for c in agar))
    c = size // 2
    draw.rounded_rectangle((c - 9, c - 138, c + 9, c + 126), 4, fill="white")
    disc = disc.rotate(angle, resample=Image.Resampling.BICUBIC, fillcolor=agar)
    photo = Image.new("RGB", (size, size), (35, 50, 62))
    mask = Image.new("L", (size, size))
    ImageDraw.Draw(mask).ellipse((18, 18, size - 18, size - 18), fill=255)
    photo.paste(disc, (0, 0), mask)
    ImageDraw.Draw(photo).ellipse((16, 16, size - 16, size - 16), outline=(221, 221, 221), width=5)
    return photo


def main():
    shutil.rmtree(OUT, ignore_errors=True)
    for seed, (folder, stem, angle, agar) in enumerate(PHOTOS):
        path = OUT / "photos" / folder / f"{stem}.png"
        path.parent.mkdir(parents=True, exist_ok=True)
        plate(angle, agar, seed).save(path, optimize=True)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, values, cats, label in (("EST_MIC", EST, CAT, "Rounded MIC"), ("AD_MIC", AD, ALT, "MIC")):
        ws = wb.create_sheet(name)
        ws.append(["Isolate ID"] + [t for d in DRUGS for t in (f"{d} {label} (ug/mL)", f"{d} Interpretation")])
        for i, iso in enumerate(ISOLATES):
            ws.append([iso] + [v for d in DRUGS for v in (values[d][i], cats[d][i])])
    ws = wb.create_sheet("McFarland")
    ws.append([None] + [d for d in DRUGS for _ in range(2)])
    ws.append(["Isolate ID"] + ["E-strip", "Agar dilution"] * len(DRUGS))
    for iso in ISOLATES:
        ws.append([iso] + [0.5] * (2 * len(DRUGS)))
    for name, cats in (("Disc_Diffusion", ALT), ("WGS", CAT)):
        ws = wb.create_sheet(name)
        ws.append(["Isolate ID"] + DRUGS + ["Population", "Study time", "Place", "Specimen type"])
        for i, iso in enumerate(ISOLATES):
            ws.append([iso] + [cats[d][i] for d in DRUGS] + ["Demo group", "2000", "Demo site", "Demo specimen"])
    # Layout of the reference sheet only: invented numbers, not a clinical standard.
    ws = wb.create_sheet("Breakpoints")
    ws.append(["Fictional reference table for software tests"])
    ws.append([None, None, None, None, "36 (demo layout)"])
    ws.append(["Antibiotic"])
    ws.append(["Penicillin G", None, None, None, 0.1, "0.2-1", 2, 0.25, 1])
    ws.append(["Ciprofloxacin", None, None, None, 0.1, "0.2-0.5", 1, 0.001, 0.008])
    wb.save(OUT / "mic.xlsx")
    (OUT / "aliases.csv").write_text("alias,canonical_id\nDEMO-OLD,DEMO-C\n", encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
