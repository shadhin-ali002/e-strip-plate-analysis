# Changelog

## 1.0.0 — 2026-12-01

First release.

- Code organised as the installable package `ng_estrip` (`src/` layout) with sub-packages `core`, `io`,
  `imaging` and `galleries`. Installs an `ng-estrip` command; `python run_estrip.py` still works.
- Outputs are unchanged from the original code.
- New tests: CLI argument validation, photo names, identifiers and dates, strip angle, and end-to-end runs on a
  synthetic plate set with and without OpenCV.
- Added `pyproject.toml`, licence (MIT), citation file, output documentation and a GitHub Actions test workflow.
