"""Shared helpers: make `ng_estrip` importable without installation and run the CLI."""
from __future__ import annotations

import csv
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
FIXTURES = ROOT / "tests" / "fixtures"
if str(ROOT / "src") not in sys.path:
    sys.path.insert(0, str(ROOT / "src"))


def run_cli(*args, cwd):
    """Run the command line through `run_estrip.py`; return (returncode, stdout, stderr)."""
    result = subprocess.run([sys.executable, str(ROOT / "run_estrip.py"), *map(str, args)],
                            cwd=cwd, capture_output=True, text=True)
    return result.returncode, result.stdout, result.stderr


def run_folder(stdout: str) -> Path:
    """The run folder is the last line the CLI prints."""
    return Path(stdout.strip().splitlines()[-1])


def read_csv(path: Path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def image_index(run: Path):
    return read_csv(run / "02_Plate_Photos/EST_Photos/image_index.csv")


def status_rows(run: Path):
    return read_csv(run / "05_Other_Outputs/run_status.csv")
