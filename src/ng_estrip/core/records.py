"""Plate and method-comparison records shared by the galleries."""
from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from ng_estrip.core.constants import (
    ANTIBIOTIC_SHORT,
    IMAGE_TYPE_RAW_JPG,
)
from ng_estrip.core.ids import (
    base_isolate_key,
    canonical,
    match_isolate_key,
    normalize_isolate,
)
from ng_estrip.io.photo_index import (
    strip_junk_suffixes,
)


@dataclass
class PlateRecord:
    image_path: Path
    isolate: str
    antibiotic: str
    mic_value: Optional[str] = None
    category: str = "Unknown"
    mcfarland: Optional[str] = None
    source_folder: str = ""
    image_type: str = IMAGE_TYPE_RAW_JPG  # one of the three types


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


def display_isolate_label(rec: "PlateRecord") -> str:
    """Clean IsolateID_ABX short label for slides / DOCX captions."""
    iso = strip_junk_suffixes(rec.isolate) or rec.isolate
    short = ANTIBIOTIC_SHORT.get(rec.antibiotic, "")
    if short:
        return f"{iso}_{short}"
    return iso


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


def category(value):
    return {"s":"S","sensitive":"S","susceptible":"S","i":"I","intermediate":"I","r":"R","resistant":"R"}.get(str(value).strip().lower())
