# Verification

The source release passed the following Linux/Python 3.12 checks with fictional fixtures.

| Workflow | Check | Result |
|---|---|---|
| E-strip | Match the drawn photo to DEMO-A, align the strip using OpenCV, verify the image files, master presentation and workbook-derived MIC of 0.25 µg/mL. | Passed |

To run the example test in this repository, install its requirements, then run `python -m unittest discover -s tests -v`. These checks cover software behavior. The source release did not validate clinical performance, full assembly calling with BLAST+, or Docker-based tree inference.
