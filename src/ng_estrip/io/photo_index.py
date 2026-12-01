"""Isolate, antibiotic and date recognition from photo paths."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Optional, Tuple

from ng_estrip.core.constants import (
    VALID_EXTENSIONS,
)

ALL_IN_ONE_FOLDER_PATTERNS = (
    "all_in_one",
    "all-in-one",
    "allinone",
    "all_in_one_mic",
    "all_in_one_mic_plates",
    "02. all_in_one_mic_plates",
    "all_in_one_mic_onlyplates",
    "onlyplates",
    "circular",
)


ANTIBIOTIC_CODE_MAP = {
    "spc": "Spectinomycin", "spt": "Spectinomycin", "spec": "Spectinomycin",
    "spectinomycin": "Spectinomycin",
    "cro": "Ceftriaxone", "ctr": "Ceftriaxone", "ceftriaxone": "Ceftriaxone",
    "azm": "Azithromycin", "azi": "Azithromycin", "azith": "Azithromycin",
    "azithromycin": "Azithromycin",
    "cip": "Ciprofloxacin", "cipro": "Ciprofloxacin", "ciprofloxacin": "Ciprofloxacin",
    "tet": "Tetracycline", "te": "Tetracycline", "tc": "Tetracycline", "tetracycline": "Tetracycline",
    "pen": "Penicillin G", "p": "Penicillin G", "pg": "Penicillin G",
    "penicillin": "Penicillin G", "penicilling": "Penicillin G",
    "penicillin-g": "Penicillin G", "penicillin_g": "Penicillin G",
    "penicillng": "Penicillin G",
    "cfm": "Cefixime", "cf": "Cefixime", "cefixime": "Cefixime",
    "fep": "Cefepime", "pm": "Cefepime", "cefepime": "Cefepime",
}


def lookup_antibiotic(token: str) -> Optional[str]:
    if not token:
        return None
    normalized = re.sub(r"[^a-z0-9]", "", str(token).strip().lower())
    if not normalized:
        return None
    if normalized in ANTIBIOTIC_CODE_MAP:
        return ANTIBIOTIC_CODE_MAP[normalized]
    without_digits = re.sub(r"\d+$", "", normalized)
    if without_digits in ANTIBIOTIC_CODE_MAP:
        return ANTIBIOTIC_CODE_MAP[without_digits]
    for code, full in ANTIBIOTIC_CODE_MAP.items():
        nc = re.sub(r"[^a-z0-9]", "", code.lower())
        if len(nc) >= 3 and nc in normalized:
            return full
    return None


def is_all_in_one_folder(name: str) -> bool:
    n = re.sub(r"[^a-z0-9]", "", name.strip().lower())
    for pat in ALL_IN_ONE_FOLDER_PATTERNS:
        p = re.sub(r"[^a-z0-9]", "", pat)
        if p in n or n in p:
            return True
    return False


def strip_junk_suffixes(name: str) -> str:
    """
    Aggressively clean isolate IDs from labeled filenames.

    Turns e.g.:
      900001_SPC_15012000_circ  → 900001
      ATCC49226_PG_16012000_circ → ATCC49226
      X0001_TE_17012000          → X0001
      X0002.1_SPC_15012000_circ  → X0002.1
    """
    s = str(name).strip()
    # common trailing tags
    s = re.sub(r"(?i)[_\-\s]*(circ|circular|onlyplate|only_plate|whitebg|transparent|raw|aligned|cropped)$", "", s)
    # antibiotic code + optional date + optional circ
    abx_codes = (
        r"SPC|SPT|SPEC|SPECTINOMYCIN|PG|PEN|PENICILLIN|CIP|CIPRO|CIPROFLOXACIN|"
        r"AZM|AZI|AZITH|AZITHROMYCIN|TET|TE|TC|TETRACYCLINE|"
        r"CRO|CTR|CEFTRIAXONE|CFM|CF|CEFIXIME|FEP|PM|CEFEPIME"
    )
    s = re.sub(
        rf"(?i)[_\-\s]+({abx_codes})([_\-\s]*\d{{6,8}})?([_\-\s]*(circ|circular))?$",
        "",
        s,
    )
    # leftover trailing dates
    s = re.sub(r"[_\-\s]\d{6,8}$", "", s)
    s = re.sub(r"[_\-\s]\d{4}[01]\d[0-3]\d$", "", s)

    return s.strip("_- .") or str(name).strip()


def extract_label_parts(source: Path) -> Tuple[str, Optional[str]]:
    """
    Parse isolate + antibiotic from labeled filenames.

    Supports both:
      900001_SPC_15012000.jpg          → isolate=900001, abx=Spectinomycin
      900001_SPC_15012000_circ.jpg     → isolate=900001, abx=Spectinomycin
      900001_SPC_15012000_circ.png     → isolate=900001, abx=Spectinomycin
      X0003_TE_17012000_circ.jpg       → isolate=X0003,  abx=Tetracycline
    """
    stem = source.stem.strip()
    # Drop trailing style tags so antibiotic is not hidden behind _circ
    stem_work = re.sub(
        r"(?i)[_\-\s]*(circ|circular|onlyplate|only_plate|whitebg|white_bg|transparent|raw|aligned|cropped)$",
        "",
        stem,
    ).strip("_- ")
    tokens = list(re.finditer(r"[^_\-\s]+", stem_work))
    parts = [t.group() for t in tokens]
    isolate = stem_work
    antibiotic: Optional[str] = None
    abx_idx: Optional[int] = None

    # Scan tokens from the right for an antibiotic code (skip pure dates)
    for i in range(len(parts) - 1, -1, -1):
        tok = parts[i]
        if re.fullmatch(r"\d{6,8}", tok):
            continue  # date-like
        abx = lookup_antibiotic(tok)
        if abx:
            antibiotic = abx
            abx_idx = i
            break

    if abx_idx is not None:
        # isolate = everything before the antibiotic token (drop trailing date tokens)
        iso_parts = parts[:abx_idx]
        # also drop a trailing date if present just after abx was removed
        while len(iso_parts) > 1 and re.fullmatch(r"\d{6,8}", iso_parts[-1]):
            iso_parts.pop()
        # Rejoin with "_", but keep a hyphen that is part of the ID (DEMO-A stays DEMO-A)
        isolate = "".join(
            part if i == 0 else ("-" if stem_work[tokens[i - 1].end():tokens[i].start()] == "-" else "_") + part
            for i, part in enumerate(iso_parts)
        ) if iso_parts else stem_work

    # Parent-folder fallback
    if antibiotic is None:
        for parent in (source.parent, *source.parents):
            antibiotic = lookup_antibiotic(parent.name)
            if antibiotic:
                break
            m = re.match(r"^\d+[_\-\s]*(.+)$", parent.name.strip())
            if m:
                antibiotic = lookup_antibiotic(m.group(1))
                if antibiotic:
                    break

    # Strip leading long numeric barcodes
    leading = re.match(r"^\d{9,}[_-](.+)$", isolate)
    if leading:
        isolate = leading.group(1)

    isolate = strip_junk_suffixes(isolate)
    # final date strip if still attached
    isolate = re.sub(r"[_\-\s]\d{6,8}$", "", isolate)
    isolate = isolate.strip("_- ") or stem_work or stem
    return isolate, antibiotic


def parse_isolate_folder_name(folder_name: str) -> Optional[str]:
    """
    Parse isolate ID from folder names in the isolate-folder layout.

    Examples
    --------
    IsolateID_900001              → 900001
    IsolateID_X0001               → X0001
    IsolateID_X0002               → X0002
    IsolateID_QC_ATCC49226        → ATCC49226
    IsolateID_900002_(X0004)      → 900002
    IsolateID_X_0005              → X0005 (normalized)
    PG_Trial_X0006_18012000       → PG_Trial_X0006 (date stripped when no IsolateID)
    """
    name = (folder_name or "").strip()
    if not name:
        return None
    m = re.match(r"(?i)^isolate[_\s-]*id[_\s-]*(.+)$", name)
    if m:
        rest = m.group(1).strip(" _-")
        # Drop parenthetical suffixes e.g. (X0004)
        rest = re.sub(r"\s*\([^)]*\)\s*", "", rest).strip(" _-")
        # QC_ATCC49226 → ATCC49226
        rest2 = re.sub(r"(?i)^qc[_\s-]*", "", rest).strip(" _-")
        if rest2:
            rest = rest2
        # Collapse X_0005 → X0005 when single letter + underscore + digits
        rest = re.sub(r"(?i)^([A-Za-z])[_\s-]+(\d+)$", r"\1\2", rest)
        return rest or None
    # Non IsolateID folders that are clearly not antibiotic / all-in-one bags
    if is_all_in_one_folder(name):
        return None
    if lookup_antibiotic(name):
        return None
    # Trial folders etc. – use folder name without trailing 6–8 digit dates
    cleaned = re.sub(r"[_\-\s]\d{6,8}$", "", name).strip(" _-")
    return cleaned or name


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
