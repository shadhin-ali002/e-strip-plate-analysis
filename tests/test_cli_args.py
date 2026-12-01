"""Argument validation of the command line."""
import tempfile
import unittest
from pathlib import Path

from _support import EXAMPLES, run_cli


class ArgumentTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.work = Path(temp.name)

    def assert_usage_error(self, *args, message):
        code, _, err = run_cli(*args, "--output", self.work / "out", cwd=self.work)
        self.assertEqual(code, 2)
        self.assertIn(message, err)
        self.assertFalse((self.work / "out").exists())

    def test_requires_photos(self):
        self.assert_usage_error(message="Supply --est-raw")

    def test_missing_photo_folder(self):
        self.assert_usage_error("--est-raw", self.work / "absent", message="Supply a valid input folder")

    def test_missing_workbook(self):
        self.assert_usage_error("--est-raw", EXAMPLES / "images", "--workbook", self.work / "absent.xlsx",
                                message="Missing input file")

    def test_output_inside_photo_folder(self):
        photos = self.work / "photos"
        photos.mkdir()
        code, _, err = run_cli("--est-raw", photos, "--output", photos / "out", cwd=self.work)
        self.assertEqual(code, 2)
        self.assertIn("distinct from the output tree", err)

    def test_bad_alias_file(self):
        bad = self.work / "aliases.csv"
        bad.write_text("old,new\nX,Y\n", encoding="utf-8")
        self.assert_usage_error("--est-raw", EXAMPLES / "images", "--aliases", bad,
                                message="Expected alias,canonical_id")

    def test_version(self):
        from ng_estrip import __version__

        code, out, _ = run_cli("--version", cwd=self.work)
        self.assertEqual(code, 0)
        self.assertIn(__version__, out)


if __name__ == "__main__":
    unittest.main()
