# E-strip plate analysis

[![Tests](https://github.com/shadhin-ali002/e-strip-plate-analysis/actions/workflows/tests.yml/badge.svg)](https://github.com/shadhin-ali002/e-strip-plate-analysis/actions/workflows/tests.yml)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
[![License: MIT](https://img.shields.io/badge/license-MIT-green)](LICENSE)

`ng-estrip` is a command-line tool that organises E-strip plate photographs of *Neisseria gonorrhoeae*
isolates. For a folder of photos it:

1. recognises the isolate, antibiotic and date from folder and file names, and keeps the latest capture of
   each isolate and antibiotic;
2. finds the dish, turns the strip vertical, and crops the plate (OpenCV, or Pillow/SciPy when OpenCV is absent);
3. labels each image with the rounded MIC **recorded in your MIC workbook**;
4. writes an image index and PowerPoint, Word and PDF galleries.

It does not read the MIC from the photo. Without a workbook record the MIC is shown as missing.

## Install

Python 3.11 or newer. On Windows PowerShell:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e .
```

On macOS or Linux use `python3 -m venv .venv` and `.venv/bin/python`. Without installing, you can also run
`pip install -r requirements.txt` and call `python run_estrip.py` instead of `ng-estrip`.

## Quick start

```powershell
.\.venv\Scripts\ng-estrip.exe --est-raw examples/images --workbook examples/demo_mic.xlsx
.\.venv\Scripts\ng-estrip.exe --est-raw tests/fixtures/plate_demo/photos --workbook tests/fixtures/plate_demo/mic.xlsx --aliases tests/fixtures/plate_demo/aliases.csv
```

The first command processes one drawn plate. The second uses a larger synthetic set. Each takes about 15 seconds.

| Option | Purpose |
|---|---|
| `--est-raw` | Folder of plate photos (required) |
| `--workbook` | MIC workbook (`.xlsx`) supplying MICs, categories and McFarland values |
| `--aliases` | `alias,canonical_id` CSV to reconcile historical IDs |
| `--output` | Parent folder for timestamped runs (default `outputs/`) |

## Outputs

```
outputs/Run_<timestamp>/
├── 02_Plate_Photos/EST_Photos/
│   ├── image_index.csv            source photo, isolate, antibiotic, alignment, MIC, generated image
│   ├── IsolateID_<id>/            cropped, circular and labelled images per isolate
│   ├── NG_MIC_Info_Labeled/       infographic panels (PNG) and editable decks
│   ├── EST_Master.pptx            all plates, with per-isolate, raw, dual, circular and summary decks beside it
│   ├── EST_Gallery.docx
│   └── EST_Gallery.pdf
└── 05_Other_Outputs/              run_status.csv (matches to review, failures) and analysis.log
```

Read `run_status.csv` after every run: it lists photos that could not be matched, or whose folder and file
names disagree. [docs/outputs.md](docs/outputs.md) describes every file and
[docs/data-formats.md](docs/data-formats.md) the inputs.

## Project layout

```
src/ng_estrip/
├── cli.py         command line and run sequence
├── pipeline.py    match, crop, index and build the galleries
├── core/          identifiers, aliases, audit trail, constants, plate records
├── io/            MIC workbook reader, photo-name recognition
├── imaging/       dish detection, strip alignment, labels, infographic panels
└── galleries/     PowerPoint, Word and PDF builders
tests/             unit, CLI and end-to-end tests with a synthetic plate set
examples/          fictional demo photo, workbook and alias file
```

## Testing

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

[docs/verification.md](docs/verification.md) says what is tested, what is not validated, and the known limitations.

## Data privacy

All example and test data are fictional or drawn. Keep real photos and workbooks in `data/` or `private/`.
Both folders, and `outputs/`, are git-ignored.

## Citation

If you use this software, please cite it using [CITATION.cff](CITATION.cff).

## License

[MIT](LICENSE) © 2026 Md. Shadhin Ali
