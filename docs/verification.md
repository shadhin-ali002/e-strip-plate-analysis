# Verification

Run the checks with:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

| Check | What it covers | Data |
|---|---|---|
| `test_cli_example` | Matches the drawn photo to DEMO-A, MIC 0.25 µg/mL, three images; fails cleanly without photos | Fictional |
| `test_cli_args` | Rejects missing inputs, bad alias files and an output folder inside the photo folder | — |
| `test_plate_demo` | Whole workflow with OpenCV and with the Pillow/SciPy fallback: MIC matching, aliases, QC strain, latest capture, collision and review messages, alignment results, and that every gallery opens | Synthetic plates (`tests/fixtures/make_plate_demo.py`) |
| `test_units` | QC-strain names, alias rules, photo names, dates, MIC parsing, strip angle | Fictional |

When this repository was restructured (v1.0.0), four runs (the example; the synthetic set with OpenCV, without
OpenCV, and without a workbook) were compared with the original code: all 186 output files matched. Images
were compared by pixels, PowerPoint and Word files by their contents, PDFs by rendered pages and text.
Timestamps, random temporary-file names and the run log were left out of the comparison.

## Known limitations

- **Hyphens in file names.** A hyphenated isolate ID in a *file name* is read with underscores (`DEMO-B` becomes
  `DEMO_B`). Inside an `IsolateID_...` folder the folder name is used, so the plate still matches, but the check
  that compares folder and file name cannot detect a plate filed under the wrong isolate. Outside such
  a folder the plate does not match the workbook. Check these photos by eye.
- **Tilted strips.** The OpenCV route turns only strips that are already close to vertical. In the synthetic set,
  strips up to 5° were aligned and a 40° strip was reported as `strip orientation uncertain`.
- The agreement matrix on the infographic panels marks E-strip / agar-dilution agreement only.

## Not validated

These checks cover software behaviour on drawn plates and fictional values. They do **not** establish clinical
or diagnostic performance, or alignment accuracy on real photographs. The tool does not read MICs from images.
Review results before using them.
