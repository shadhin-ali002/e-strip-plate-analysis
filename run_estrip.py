"""Run e strip plate analysis from any working directory."""
import argparse
from datetime import datetime
from pathlib import Path
import logging


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--est-raw", type=Path, help="Raw E-strip photo directory")
    parser.add_argument("--workbook", type=Path, help="MIC workbook")
    parser.add_argument("--aliases", type=Path, help="Private alias,canonical_id CSV")
    parser.add_argument("--output", type=Path, default=Path("outputs"), help="Parent of timestamped run folders")
    args = parser.parse_args()
    from estrip import engine
    if not args.est_raw:
        parser.error("Supply --est-raw")
    for name, value in vars(args).items():
        if name == "output" or not isinstance(value, Path):
            continue
        if name in {"wgs_base", "est_raw"}:
            if not value.is_dir() or args.output.resolve().is_relative_to(value.resolve()):
                parser.error(f"Supply a valid input folder distinct from the output tree: {value}")
        elif not value.is_file():
            parser.error(f"Missing input file: {value}")
    try:
        aliases = engine.load_aliases(args.aliases)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    engine.ALIASES.clear()
    engine.ALIASES.update(aliases)
    started = datetime.now().astimezone()
    root = args.output / ("Run_" + started.strftime("%Y%m%d_%H%M%S_%f"))
    root.mkdir(parents=True)
    other = root / "05_Other_Outputs"
    other.mkdir()
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s",
                        handlers=[logging.StreamHandler(), logging.FileHandler(other / "analysis.log", encoding="utf-8")])
    audit = engine.Audit()
    try:
        from estrip.galleries import est_gallery

        book = engine.read_master(args.workbook, audit) if args.workbook else engine.Phenotypes()
        folder = root / "02_Plate_Photos"
        folder.mkdir()
        est_gallery(args.est_raw, folder, book, audit)
        import csv
        index = folder / "EST_Photos/image_index.csv"
        with index.open(encoding="utf-8-sig", newline="") as handle:
            count = sum(bool(row["Generated image"]) for row in csv.DictReader(handle))
        audit.add("E-strip photo outputs", "ok" if count else "failed", f"{count} generated image records")
        if not (folder / "EST_Photos" / "EST_Master.pptx").is_file():
            audit.add("E-strip gallery", "failed", "No master presentation produced")
    except Exception as exc:
        logging.exception("Workflow error")
        audit.add("run", "failed", str(exc))
    finally:
        engine.csv_write(other / "run_status.csv", ["Stage", "Status", "Detail"], audit.rows)
    print(root)
    return int(any(status == "failed" for _, status, _ in audit.rows))


if __name__ == "__main__":
    raise SystemExit(main())
