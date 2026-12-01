"""Isolate identifier normalisation and alias handling."""
from __future__ import annotations

import csv
import re

from ng_estrip.core.constants import (
    QC,
)

ALIASES = {}


def canonical(value):
    name = str(value).strip().upper()
    if re.fullmatch(r"(QC[ _-]*)?ATCC[ _-]*49226([ _-]*(QC|CONTROL))?", name):
        return QC
    return ALIASES.get(name, name)


def load_aliases(path):
    """Read a one-step private mapping before workbook and filename matching."""
    aliases = {}
    if path is None:
        return aliases
    with path.open(encoding="utf-8-sig", newline="") as handle:
        rows = csv.DictReader(handle)
        if rows.fieldnames != ["alias", "canonical_id"]:
            raise ValueError("Expected alias,canonical_id in the alias CSV")
        for number, row in enumerate(rows, 2):
            alias = (row["alias"] or "").strip().upper()
            target = (row["canonical_id"] or "").strip().upper()
            if not alias or not target or alias in aliases or None in row:
                raise ValueError(f"Empty or duplicate alias, or extra field, on row {number}")
            if alias == QC or target == QC:
                raise ValueError("The quality-control identity is reserved")
            aliases[alias] = target
    if set(aliases) & set(aliases.values()):
        raise ValueError("Map aliases directly to final canonical IDs")
    return aliases


def safe_name(value):
    return re.sub(r'[^\w. -]', '_', str(value)).strip('. ') or 'unnamed'


def normalize_isolate(s):
    return canonical(s)


def match_isolate_key(s):
    return canonical(s)


def base_isolate_key(s):
    return canonical(s)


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
