"""Ordered writes with a property reset through Python and the JSON command channel."""

import io
import unittest
import zipfile

from _support import L, fixture
from litchi_py import BatchMode, File
from litchi_py.types import BatchProps, SetItem


def document_xml(file: File) -> bytes:
    with zipfile.ZipFile(io.BytesIO(file.to_bytes())) as archive:
        return archive.read("word/document.xml")


class PropertyReset(unittest.TestCase):
    def check_write(self, source: File, path: str, props: BatchProps) -> bytes:
        written = source.set(path, props)
        item: SetItem = {"command": "set", "path": path, "props": props}
        for mode in (BatchMode.Atomic, BatchMode.BestEffort):
            commit = source.batch([item], mode=mode)
            self.assertEqual(commit.file.to_bytes(), written.to_bytes())
            assert commit.patch is not None
            self.assertEqual(commit.patch.inverse().apply(commit.file).to_bytes(), source.to_bytes())
        return document_xml(written)

    def test_border_order(self) -> None:
        source = L.open(fixture("microsoft-office/word/word-tables-layout.docx"))
        for path in ("/body/tbl[1]", "/body/tbl[1]/tr[1]/tc[1]"):
            border = "single;8;0000FF"
            self.assertIn(b"<w:top ", self.check_write(
                source, path, {"border.all": None, "border.top": border}))
            self.assertNotIn(b"<w:top ", self.check_write(
                source, path, {"border.top": border, "border.all": None}))
