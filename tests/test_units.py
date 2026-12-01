"""Identifiers, photo names, dates, aliases and strip geometry."""
import tempfile
import unittest
from pathlib import Path

import _support  # noqa: F401
import numpy as np

from ng_estrip.core.ids import ALIASES, canonical, load_aliases, safe_name
from ng_estrip.io.photo_index import extract_date_key_from_path, extract_label_parts, parse_isolate_folder_name
from ng_estrip.io.workbook import drug_name, measurement


class IdentifierTest(unittest.TestCase):
    def test_qc_names(self):
        for name in ("ATCC 49226", "atcc49226", "QC_ATCC_49226", "ATCC-49226 control"):
            self.assertEqual(canonical(name), "ATCC49226")

    def test_aliases(self):
        self.addCleanup(ALIASES.clear)
        with tempfile.TemporaryDirectory() as work:
            path = Path(work) / "a.csv"
            path.write_text("alias,canonical_id\nold-1,new-1\n", encoding="utf-8")
            self.assertEqual(load_aliases(path), {"OLD-1": "NEW-1"})
            for bad in ("alias,canonical_id\nA,B\nA,C\n", "alias,canonical_id\nA,B\nB,C\n",
                        "alias,canonical_id\nA,ATCC49226\n", "alias,canonical_id\nA,\n"):
                path.write_text(bad, encoding="utf-8")
                with self.assertRaises(ValueError):
                    load_aliases(path)

    def test_safe_name(self):
        self.assertEqual(safe_name("a/b:c"), "a_b_c")
        self.assertEqual(safe_name(".."), "unnamed")


class PhotoNameTest(unittest.TestCase):
    def test_labels(self):
        for name, expected in (("900001_SPC_15012000.jpg", ("900001", "Spectinomycin")),
                               ("X0002.1_SPC_15012000_circ.jpg", ("X0002.1", "Spectinomycin")),
                               ("ATCC49226_PG_16012000.jpg", ("ATCC49226", "Penicillin G")),
                               ("X0003_TE.png", ("X0003", "Tetracycline"))):
            self.assertEqual(extract_label_parts(Path(name)), expected)

    def test_folders(self):
        self.assertEqual(parse_isolate_folder_name("IsolateID_900002_(X0004)"), "900002")
        self.assertEqual(parse_isolate_folder_name("IsolateID_QC_ATCC49226"), "ATCC49226")
        self.assertEqual(parse_isolate_folder_name("IsolateID_DEMO-A"), "DEMO-A")

    def test_dates(self):
        for name in ("X_PG_15012000.png", "X_PG_20000115.png", "X_PG_150100.png"):
            self.assertEqual(extract_date_key_from_path(Path(name))[0], 20000115)
        self.assertEqual(extract_date_key_from_path(Path("X_PG.png"))[0], 0)

    def test_hyphenated_ids(self):
        for name, isolate in (("DEMO-B_CIP_15012000.png", "DEMO-B"), ("DEMO-B-CIP.png", "DEMO-B"),
                              ("AB-12-3_TET_circ.jpg", "AB-12-3"), ("AB 12_TET.jpg", "AB_12"),
                              ("AB_12_TET.jpg", "AB_12"), ("AB-12_15012000_TET.jpg", "AB-12")):
            self.assertEqual(extract_label_parts(Path(name))[0], isolate)


class WorkbookValueTest(unittest.TestCase):
    def test_measurement(self):
        self.assertEqual(measurement("<=0.016"), ("<=", 0.016))
        self.assertEqual(measurement(">256"), (">", 256.0))
        for bad in ("", "R", "0", "-1"):
            self.assertIsNone(measurement(bad)[1])

    def test_drug_name(self):
        self.assertEqual(drug_name("Penicillin G Rounded MIC (ug/mL)"), "Penicillin G")
        self.assertIsNone(drug_name("Isolate ID"))


class StripAngleTest(unittest.TestCase):
    def test_small_tilt_is_measured(self):
        try:
            import cv2
        except ImportError:
            self.skipTest("OpenCV not installed")
        from ng_estrip.imaging.crop import _label_find_strip_angle, _PlateCircle

        for tilt in (-5, 0, 5):
            image = np.full((600, 600, 3), 110, np.uint8)
            cv2.rectangle(image, (288, 110), (312, 480), (255, 255, 255), -1)
            turn = cv2.getRotationMatrix2D((300, 300), tilt, 1)
            image = cv2.warpAffine(image, turn, (600, 600), borderValue=(110, 110, 110))
            angle, confidence = _label_find_strip_angle(image, _PlateCircle(300, 300, 280))
            off_vertical = (angle % 180) - 90
            self.assertAlmostEqual(abs(off_vertical), abs(tilt), delta=1)
            self.assertGreaterEqual(confidence, 1.2)


if __name__ == "__main__":
    unittest.main()
