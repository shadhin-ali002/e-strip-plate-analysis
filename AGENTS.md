# AGENTS.md

Guidance for AI coding agents working in this repository.

## What this is

`e-strip-plate-analysis` (package `ng_estrip`, command `ng-estrip`) is a Python command-line tool for E-strip
plate photos of *Neisseria gonorrhoeae* isolates, published by Md. Shadhin Ali (`shadhin-ali002`). It matches
photos to a MIC workbook, aligns and crops plates, labels them with the **workbook** MIC, and writes image
indexes and PPTX/DOCX/PDF galleries. It never reads a MIC from a photo.

**Image, PowerPoint, Word and PDF output is kept on purpose** (owner's decision, 2026-12-01). The rule in the
sibling repo `amr-analysis-and-visualization` that bans image output does not apply here.

It is one of five sibling repos. Each must run on its own.

## Files

| Path | Purpose |
| --- | --- |
| `src/ng_estrip/cli.py` | Argument parsing and the run sequence |
| `src/ng_estrip/pipeline.py` | `est_gallery`: match, crop, index, build all galleries |
| `src/ng_estrip/core/` | `constants.py`, `ids.py` (canonical IDs, aliases), `audit.py`, `records.py` (plate and comparison records) |
| `src/ng_estrip/io/` | `workbook.py` (MIC workbook), `photo_index.py` (isolate / antibiotic / date from paths) |
| `src/ng_estrip/imaging/` | `crop.py` (dish and strip detection), `info_image.py`, `infographic.py` (matplotlib panels) |
| `src/ng_estrip/galleries/` | `pptx_common.py`, `pptx_slides.py`, `pptx_decks.py`, `pptx_summary.py`, `pptx_infographic.py`, `docx_gallery.py`, `pdf_gallery.py` |
| `run_estrip.py` | Runs the CLI from a checkout without installing |
| `tests/` | `unittest` suite; `fixtures/plate_demo` is made by `fixtures/make_plate_demo.py` |
| `docs/` | `data-formats.md`, `outputs.md`, `verification.md` (with known limitations) |
| `LICENSE` | MIT. Don't change it without the owner's request |

## Setup and checks

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e . ruff
.\.venv\Scripts\python.exe -m ruff check src tests
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Expected: ruff clean and 30 tests pass, one of them an expected failure (about 30 s). CI runs the same on
Ubuntu and Windows. Write manual run output outside the repo or to `outputs/` (git-ignored).

## Rules

- **Do not change results.** Refactors must keep file names, folder names, columns, labels and images identical.
  Changes to matching, alignment or thresholds need the owner's explicit request.
- **Known bug, awaiting the owner's decision:** hyphenated IDs in file names become underscored
  (`extract_label_parts`), so the folder/filename check misses misfiled plates. `test_units` pins it with
  `expectedFailure`; `docs/verification.md` documents it.
- **Move code, don't rewrite it.** Keep `cli.py` imports lazy so `--help` stays fast.
- **Never commit real data.** No real isolate IDs, clinical data, lab photos or workbooks. `data/`, `private/`,
  `outputs/` and `.env` are git-ignored. Examples stay fictional (`DEMO-*`) and drawn.
- **No personal details or local paths** in code, docs or file metadata.
- **Facts must be real.** Keep `docs/verification.md` honest.
- **Keep it cross-platform.** Use `pathlib`; fonts must fall back when not installed.

## Publishing

Remote: `https://github.com/shadhin-ali002/e-strip-plate-analysis`. Commit, push or change visibility only when
the owner asks.
