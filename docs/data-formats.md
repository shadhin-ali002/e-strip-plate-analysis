# Input formats

## Photos (`--est-raw`)

```
<est-raw>/
└── IsolateID_<isolate>/
    └── <isolate>_<antibiotic code>_<date>.jpg
```

- Types: JPG, PNG, TIFF, BMP and WebP. Folders named `_NEEDS_REVIEW` are ignored.
- The isolate comes from the `IsolateID_...` folder when there is one, otherwise from the file name.
- Antibiotic codes include SPC, PG, CIP, AZM, TET, CRO, CFM and FEP, and full names. If the file name has no
  code, a parent folder name is tried.
- The date is optional: `DDMMYYYY`, `YYYYMMDD` or `DDMMYY`. The latest one is used when a plate was photographed more
  than once; without dates, the file's modification time decides.
- Photograph the dish so that the strip is close to vertical (see the limitations in `verification.md`).

## MIC workbook (`--workbook`)

An `.xlsx` file with the five sheets of `examples/demo_mic.xlsx`: `EST_MIC`, `AD_MIC`, `McFarland`,
`Disc_Diffusion` and `WGS`. Keep the isolate-ID headers and the unit in MIC headers (for example
`Penicillin G Rounded MIC (ug/mL)`). Optional interpretation columns and a `Breakpoints` sheet add
categories and a breakpoint table to the galleries. `tests/fixtures/plate_demo/mic.xlsx` shows all of them
with invented values. If cells are formula-derived, save the workbook so that the calculated values are stored.

## Aliases (`--aliases`)

A CSV with the header `alias,canonical_id`. Each alias maps directly to one final ID. See
`examples/demo_aliases.csv`.

Keep real inputs in the git-ignored `data/` or `private/` folders.
