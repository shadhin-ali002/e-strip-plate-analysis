# Outputs

Each run creates `Run_<timestamp>/` under `--output` (default `outputs/`).

## `02_Plate_Photos/EST_Photos/`

| Path | Content |
|---|---|
| `image_index.csv` | One row per generated image: source photo, canonical ID, antibiotic, alignment method, workbook rounded MIC, generated file. Older captures are listed as `earlier capture` without an image |
| `IsolateID_<id>/NG_Raw_Images/` | Cropped, aligned plate with a label band (JPG) |
| `IsolateID_<id>/NG_Raw_W_Images/` | Circular plate on a white background, labelled (JPG) |
| `IsolateID_<id>/NG_Raw_N_Images/` | Circular plate on a transparent background, labelled (PNG) |
| `IsolateID_<id>/NG_MIC_Plate_Info/` | Plate with an isolate / antibiotic / McFarland / MIC panel (PNG) |
| `NG_MIC_Info_Labeled/` | Infographic panels in two styles (PNG) and two editable decks (PPTX). The agreement matrix marks E-strip / agar-dilution agreement only; every other cell is a dash |
| `EST_Master.pptx` | Title, breakpoints, MIC and comparison tables, all plates |
| `EST_Per_Isolate.pptx` | Plates grouped by isolate |
| `EST_Raw.pptx` | Cropped plates with method comparison |
| `EST_Dual.pptx` | White and transparent circular plates together |
| `EST_Circular.pptx` | Transparent circular plates |
| `EST_Thesis_Summary.pptx` | QC strain plus the plates with the highest image-quality scores |
| `EST_Gallery.docx`, `EST_Gallery.pdf` | MIC overview and plate gallery |

Values in the alignment column:

| Value | Meaning |
|---|---|
| `OpenCV strip alignment` | Strip found and turned vertical |
| `OpenCV: strip orientation uncertain` | Plate cropped but not rotated |
| `Pillow/SciPy strip alignment`, `Pillow/SciPy: strip orientation uncertain` | The same, without OpenCV |

## `05_Other_Outputs/`

| File | Content |
|---|---|
| `run_status.csv` | `ok`, `review`, `collision`, `skipped` or `failed` entries with a detail message |
| `analysis.log` | Full log of the run |

The command exits with status 1 if any entry is `failed`.
