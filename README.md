# E-strip plate analysis

Index photographs by isolate and antibiotic, select the latest matching capture, locate and orient the strip, crop the plate, and export labeled images and galleries. The rounded MIC printed on each image comes from the matched workbook record. The source filename, isolate ID, alignment method, workbook MIC and generated file are recorded in `image_index.csv`. An absent workbook leaves the MIC unavailable.

The example pairs a drawn image under `IsolateID_DEMO-A/` with a workbook value of 0.25 µg/mL. Open the resulting presentation or inspect the index. Real inputs may have multiple captures. Earlier captures and matching issues are recorded for review. A private alias CSV can reconcile historical IDs.

Outputs under `02_Plate_Photos/EST_Photos/` include aligned images, circular crops, labeled versions, editable presentations, a DOCX gallery and a PDF gallery. The OpenCV route performs strip alignment; the inherited Pillow/SciPy fallback is available when OpenCV is absent. Image-derived numerical endpoint reading is outside this release.

## First run on Windows

Open PowerShell in this project folder. Use Python 3.11 or newer; choose the corresponding installed interpreter in the first command.

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe run_estrip.py --est-raw examples/images --workbook examples/demo_mic.xlsx
```

Use `--output` for a custom output directory. The default is `outputs/` in the working directory. Run `python run_estrip.py --help` for all flags. Run `python -m unittest discover -s tests -v` with the project’s environment to check the supplied example. On macOS or Linux create the environment with `python3 -m venv .venv` and use `.venv/bin/python`.

[Input formats](docs/data-formats.md) · [Verification](docs/verification.md) · [Upload to GitHub](docs/github-upload.md)
