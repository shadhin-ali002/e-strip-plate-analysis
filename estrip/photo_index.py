"""Photo index routines."""
from __future__ import annotations

from .inputs import (
    re,
)

from pathlib import Path

from typing import Any, Dict, List, Optional, Tuple, Set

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
    "penicillng": "Penicillin G", "penicillng": "Penicillin G",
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
    parts = [p for p in re.split(r"[_\-\s]+", stem_work) if p]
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
        isolate = "_".join(iso_parts) if iso_parts else stem_work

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
