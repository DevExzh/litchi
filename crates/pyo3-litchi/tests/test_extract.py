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
            images = doc.extract("picture", Path(folder) / "images")
            self.assertEqual(len(images), 2)
            self.assertIn(images[0].read_bytes(), expected)
            path = "/body/p[3]/picture[1]"
            with self.assertRaises(OSError):
                doc.extract(path, images[1])
            doc.extract(path, images[1], overwrite=True)
            self.assertEqual(images[0].read_bytes(), images[1].read_bytes())
