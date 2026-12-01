"""Run the supplied example from a separate working directory."""
import tempfile
import unittest
from pathlib import Path

from _support import EXAMPLES, image_index, run_cli, run_folder


class ExampleTest(unittest.TestCase):
    def test_example(self):
        with tempfile.TemporaryDirectory() as work:
            code, out, err = run_cli("--est-raw", EXAMPLES / "images", "--workbook", EXAMPLES / "demo_mic.xlsx",
                                     "--output", Path(work) / "out", cwd=work)
            self.assertEqual(code, 0, err)
            run = run_folder(out)
            generated = [r for r in image_index(run) if r["Generated image"]]
            self.assertEqual(len(generated), 3)
            for row in generated:
                self.assertEqual(row["Canonical ID"], "DEMO-A")
                self.assertEqual(float(row["Workbook rounded E-strip MIC (µg/mL)"]), 0.25)
                self.assertTrue((run / "02_Plate_Photos" / row["Generated image"]).is_file())

    def test_folder_without_photos_fails(self):
        with tempfile.TemporaryDirectory() as work:
            empty = Path(work) / "photos"
            empty.mkdir()
            code, _, _ = run_cli("--est-raw", empty, "--output", Path(work) / "out", cwd=work)
            self.assertEqual(code, 1)


if __name__ == "__main__":
    unittest.main()
