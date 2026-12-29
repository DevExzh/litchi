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

    def test_switch_row_height_rule(self) -> None:
        path = "/body/tbl[1]/tr[1]"
        source = L.open(fixture("microsoft-office/word/word-tables-layout.docx"))
        source = source.set(path, {"height.exact": "20pt"})
        for reset in ("height.exact", "height.atLeast", "height"):
            for setting in ("height.atLeast", "height.exact", "height"):
                if setting == reset:
                    continue
                with self.subTest(reset=reset, setting=setting):
                    props: BatchProps = {reset: None, setting: "40pt"}
                    row = self.check_write(source, path, props).split(b"</w:tr>", 1)[0]
                    self.assertIn(b'w:val="800"', row)
                    if setting == "height":
                        self.assertNotIn(b"w:hRule", row)
                    else:
                        self.assertIn(f'w:hRule="{setting.split(".")[1]}"'.encode(), row)
                    row = self.check_write(source, path, dict(reversed(list(props.items()))))
                    self.assertNotIn(b"w:trHeight", row.split(b"</w:tr>", 1)[0])

    def test_required_fields_and_metadata_flags(self) -> None:
        source = L.open(fixture("microsoft-office/word/word-math-navigation.docx"))
        for report in (source.capabilities(), L.schema(L.FileFormat.Docx)):
            elements = {entry["element"]: entry["properties"] for entry in report["elements"]}
            self.assertFalse(elements["style"]["name"].get("clearable", False))
            self.assertFalse(elements["num"]["abstractNumId"].get("clearable", False))
            self.assertTrue(elements["document"]["title"].get("clearable", False))
        titled = source.set("/", {"title": "none"})
        cleared = titled.set("/", {"title": None})
        self.assertNotIn("title", cleared.get("/", 0)["format"])
        self.assertEqual(cleared.to_bytes(), cleared.set("/", {"title": None}).to_bytes())
