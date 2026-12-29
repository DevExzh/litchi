"""Save a node or a selector without changing the document."""

import tempfile
import unittest
import zipfile
from pathlib import Path

from _support import L, fixture


class ExtractTests(unittest.TestCase):
    def test_extract(self) -> None:
        source = fixture("microsoft-office/word/word-visual-objects.docx")
        with zipfile.ZipFile(source) as package:
            expected = [package.read(n) for n in package.namelist() if n.startswith("word/media/")]
        with tempfile.TemporaryDirectory() as folder:
            doc = L.open(source)
            report = doc.extract("picture", Path(folder) / "images")
            images = [Path(item["path"]) for item in report["saved"]]
            self.assertEqual(report["skipped"], [])
            self.assertIsNone(report["stopped"])
            self.assertEqual(len(images), 2)
            self.assertIn(images[0].read_bytes(), expected)
            path = "/body/p[3]/picture[1]"
            with self.assertRaises(OSError):
                doc.extract(path, images[1])
            doc.extract(path, images[1], overwrite=True)
            self.assertEqual(images[0].read_bytes(), images[1].read_bytes())

    def test_partial_selector(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            doc = L.open(fixture("ole/doc/testPictures.doc"))
            report = doc.extract("picture", folder)
            self.assertEqual(len(report["saved"]), 6)
            self.assertEqual(len(report["skipped"]), 2)
            for item in report["skipped"]:
                self.assertIn("picture", item["node"])
                self.assertTrue(item["reason"])

    def test_total_limit(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            doc = L.open(fixture("microsoft-office/word/word-visual-objects.docx"))
            report = doc.extract("picture", folder, max_bytes=83204)
            self.assertEqual(len(report["saved"]), 1)
            stopped = report["stopped"]
            assert stopped is not None
            self.assertEqual(stopped["code"], "output_too_large")
