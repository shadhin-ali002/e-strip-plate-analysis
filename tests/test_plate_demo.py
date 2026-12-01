"""End-to-end run on the synthetic plate set, with OpenCV and with the Pillow/SciPy fallback."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from _support import FIXTURES, ROOT, image_index, run_folder, status_rows
from docx import Document
from PIL import Image
from pptx import Presentation

DEMO = FIXTURES / "plate_demo"
MIC = "Workbook rounded E-strip MIC (µg/mL)"
HOW = "Selection / alignment"


class PlateDemo:
    """Shared checks; subclasses choose the imaging route."""

    prelude = ""

    @classmethod
    def setUpClass(cls):
        temp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        code = (f"import sys; {cls.prelude} sys.path.insert(0, {str(ROOT / 'src')!r}); "
                "from ng_estrip.cli import main; raise SystemExit(main(sys.argv[1:]))")
        result = subprocess.run(
            [sys.executable, "-c", code, "--est-raw", str(DEMO / "photos"), "--workbook", str(DEMO / "mic.xlsx"),
             "--aliases", str(DEMO / "aliases.csv"), "--output", temp.name],
            cwd=temp.name, capture_output=True, text=True)
        assert result.returncode == 0, result.stderr
        cls.run_dir = run_folder(result.stdout)
        cls.photos = cls.run_dir / "02_Plate_Photos/EST_Photos"
        cls.index = image_index(cls.run_dir)
        cls.status = status_rows(cls.run_dir)

    def made(self):
        return [r for r in self.index if r["Generated image"]]

    def test_matched_mics(self):
        got = {(r["Canonical ID"], r["Antibiotic"]): r[MIC] for r in self.made()}
        self.assertEqual(got, {
            ("DEMO-A", "Penicillin G"): "0.25",
            ("DEMO-A", "Ciprofloxacin"): "2",
            ("DEMO-B", "Penicillin G"): "0.5",
            ("DEMO-B", "Azithromycin"): "4",
            ("DEMO-C", "Ciprofloxacin"): "8",           # DEMO-OLD through the alias file
            ("DEMO-C", "Azithromycin"): "1",            # no isolate folder, hyphenated file name
            ("ATCC49226", "Penicillin G"): "1",
            ("DEMO-X", "Penicillin G"): "",             # not in the workbook: MIC stays unavailable
        })

    def test_three_images_per_plate(self):
        self.assertEqual(len(self.made()), 24)
        for row in self.made():
            path = self.run_dir / "02_Plate_Photos" / row["Generated image"]
            with Image.open(path) as image:
                self.assertGreater(min(image.size), 300)
                if path.suffix == ".png":
                    self.assertEqual(image.mode, "RGBA")

    def test_latest_capture_is_used(self):
        earlier = [r["Source"] for r in self.index if r[HOW] == "earlier capture"]
        self.assertEqual([Path(s).name for s in earlier], ["DEMO-A_PG_10012000.png"])

    def test_problems_are_reported(self):
        detail = [(r["Status"], r["Detail"].replace("\\", "/")) for r in self.status]
        for status, text in (("collision", "IsolateID_DEMO-A/DEMO4_AZM_15012000.png"),
                             ("collision", "IsolateID_DEMO-A/DEMO-B_CIP_20012000.png"),
                             ("review", "Unsorted/DEMO4_unlabelled.png"),
                             ("review", "DEMO-X_PG_15012000.png: no matching workbook ID")):
            self.assertTrue(any(s == status and text in d for s, d in detail), text)
        self.assertFalse(any("DEMO-B_CIP" in r["Source"] for r in self.index))
        self.assertFalse(any("_NEEDS_REVIEW" in r["Source"] for r in self.index))

    def test_galleries_open(self):
        for name in ("EST_Master", "EST_Per_Isolate", "EST_Raw", "EST_Dual", "EST_Circular", "EST_Thesis_Summary"):
            with self.subTest(name=name):
                self.assertGreater(len(Presentation(str(self.photos / f"{name}.pptx")).slides), 3)
        info = self.photos / "NG_MIC_Info_Labeled"
        self.assertEqual(len(list(info.glob("*.pptx"))), 2)
        self.assertEqual(len(list(info.rglob("*.png"))), 16)
        self.assertEqual(len(list(self.photos.glob("*/NG_MIC_Plate_Info/*.png"))), 8)
        self.assertGreaterEqual(len(Document(str(self.photos / "EST_Gallery.docx")).inline_shapes), 8)
        self.assertTrue((self.photos / "EST_Gallery.pdf").read_bytes().startswith(b"%PDF"))


class OpenCvTest(PlateDemo, unittest.TestCase):
    def test_alignment(self):
        how = {(r["Canonical ID"], r["Antibiotic"]): r[HOW] for r in self.made()}
        tilted = how.pop(("DEMO-B", "Azithromycin"))    # drawn at 40 degrees
        self.assertEqual(tilted, "OpenCV: strip orientation uncertain")
        self.assertEqual(set(how.values()), {"OpenCV strip alignment"})


class FallbackTest(PlateDemo, unittest.TestCase):
    prelude = "sys.modules['cv2'] = None;"

    def test_alignment(self):
        self.assertEqual({r[HOW] for r in self.made()}, {"Pillow/SciPy strip alignment"})


if __name__ == "__main__":
    unittest.main()
