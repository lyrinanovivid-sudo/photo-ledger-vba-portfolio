import re
import shutil
import tempfile
import unittest
from pathlib import Path

from prepare_vba import prepare

ROOT = Path(__file__).resolve().parents[1]

class TestPublicPackage(unittest.TestCase):
    def test_three_modules_roundtrip(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            shutil.copytree(ROOT / "src", root / "src")
            files = prepare(root)
            self.assertEqual(len(files), 3)
            for f in files:
                original = (root / "src" / f.name).read_text(encoding="utf-8")
                self.assertEqual(f.read_bytes().decode("cp932").replace("\r\n", "\n"), original)

    def test_named_modules_and_entry_points(self):
        expected = {"PhotoManager": ["PM_Setup", "PM_Check", "PM_Build", "PM_Swap"],
                    "SinglePhotoManager": ["SP_Setup", "SP_Build"],
                    "DemoTemplates": ["CreateDemoTemplates"]}
        for module, entrypoints in expected.items():
            src = (ROOT / "src" / (module + ".bas")).read_text()
            self.assertIn('Attribute VB_Name = "' + module + '"', src)
            for proc in entrypoints:
                self.assertRegex(src, r"(?im)^Public Sub " + proc + r"\(")

    def test_no_private_workbook_or_images(self):
        for p in ROOT.rglob("*"):
            if p.is_file():
                self.assertNotIn(p.suffix.lower(), {".xlsm", ".xlsx", ".jpg", ".jpeg", ".png", ".bmp"})

if __name__ == "__main__":
    unittest.main()
