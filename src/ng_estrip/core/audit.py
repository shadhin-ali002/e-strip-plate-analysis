"""Run audit trail, logging and CSV helper."""
from __future__ import annotations

import csv
import logging

logger = logging.getLogger("ng_analysis")


def csv_write(path, header, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as out:
        writer = csv.writer(out)
        writer.writerow(header)
        writer.writerows(rows)


class Audit:
    def __init__(self):
        self.rows = []
    def add(self, stage, status, detail):
        self.rows.append((stage, status, str(detail)))
        logger.log(logging.ERROR if status == "failed" else logging.INFO, "%s | %s | %s", stage, status, detail)
