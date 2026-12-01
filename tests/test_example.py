"""Exercise the project CLI on fictional input in a separate working directory."""
import csv
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT / "examples"


def read_csv(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


class ExampleTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.work = Path(temp.name)

    def run_workflow(self, *args):
        result = subprocess.run([sys.executable, ROOT / "run_estrip.py", *args, "--output", self.work / "out"],
                                cwd=self.work, capture_output=True, text=True)
        if result.returncode:
            raise subprocess.CalledProcessError(result.returncode, result.args,
                                                output=result.stdout, stderr=result.stderr)
        return Path(result.stdout.strip().splitlines()[-1])

    def test_example(self):
        run = self.run_workflow("--est-raw", EX / "images", "--workbook", EX / "demo_mic.xlsx")
        gallery = run / "02_Plate_Photos/EST_Photos"
        rows = read_csv(gallery / "image_index.csv")
        generated = [r for r in rows if r["Generated image"]]
        self.assertGreaterEqual(len(generated), 3)
        for row in generated:
            self.assertEqual(row["Canonical ID"], "DEMO-A")
            self.assertEqual(float(row["Workbook rounded E-strip MIC (µg/mL)"]), 0.25)
            self.assertTrue((gallery.parent / row["Generated image"]).is_file())
        self.assertTrue((gallery / "EST_Master.pptx").is_file())


if __name__ == "__main__":
    unittest.main()
