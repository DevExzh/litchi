"""``File.dump`` and the raw layer: ``parts``, ``raw``,
``add_part``, ``raw_set`` and ``validate``.

Oracles: a dump replayed with ``batch`` onto ``create`` rebuilds the text and
dumps the same items again; raw writes are visible through the unified read
API and never change the input File; the returned records and documents
have their declared types.
"""

from __future__ import annotations

import base64
import io
import struct
import typing
import unittest
import zipfile

from _support import L, fixture
from _typecheck import violations
from litchi_py import AddedPart, ErrorCode, File, FileFormat, PartInfo, PartType, RawAction, RawSetResult, ViewMode
from litchi_py.types import MetaItem, Validation


class DumpTests(unittest.TestCase):
    def test_strict_doc_replay_keeps_the_inherited_symbol_font(self) -> None:
        # One FFN with SYMBOL_CHARSET at slot zero and no run font override.
        name = "Symbol\0".encode("utf-16-le")
        record = struct.pack("<HHBBhBB", 1, 0, 39 + len(name), 0x16, 400, 2, 0)
        table = base64.b64encode(record + bytes(34) + name).decode("ascii")
        meta: MetaItem = {"command": "meta", "dumpVersion": 2, "docFonts": table}
        blank = L.create(FileFormat.Doc)
        source = blank.batch([
            meta,
            {"command": "set", "path": "/body/p[1]", "props": {"text": "ABCXYZ"}},
        ]).file
        items = L.open_bytes(source.to_bytes()).dump(strict=True)
        self.assertEqual(items[0], meta)
        result = blank.batch(items)
        self.assertEqual(L.open_bytes(result.file.to_bytes()).dump(strict=True), items)
        patch = result.patch
        assert patch is not None
        self.assertEqual(patch.inverse().apply(result.file).to_bytes(), blank.to_bytes())

    def test_doc_font_metadata_matches_the_batch_type_and_replays(self) -> None:
        items = L.open(fixture("govdocs1/doc/102760.doc")).dump()
        meta = items[0]
        self.assertEqual(violations(meta, MetaItem), [])
        self.assertIn("docFonts", meta)
        replay = L.create(FileFormat.Doc).batch(items).file
        self.assertEqual(L.open_bytes(replay.to_bytes()).dump(), items)

    def test_dump_replays_onto_create(self) -> None:
        file = L.open(fixture("ooxml/docx/table_footnotes.docx"))
        items = file.dump()
        self.assertEqual(items[0], {"command": "meta", "dumpVersion": 2})
        replay = L.create(FileFormat.Docx).batch(items).file
        self.assertEqual(replay.view(ViewMode.Text), file.view(ViewMode.Text))
        self.assertEqual(replay.dump(), items)

    def test_every_workbook_and_document_format_dumps(self) -> None:
        kinds = (
            FileFormat.Docx, FileFormat.Odt, FileFormat.Rtf, FileFormat.Xlsx,
            FileFormat.Xlsb, FileFormat.Ods, FileFormat.Pptx,
        )
        for kind in kinds:
            with self.subTest(kind=kind):
                items = L.create(kind).dump()
                self.assertEqual(items[0]["command"], "meta")
                self.assertEqual(L.create(kind).batch(items).file.dump(), items)

    def test_strict_dump_refuses_table_text_that_would_expand_past_the_attribute_limit(self) -> None:
        blank = L.create(FileFormat.Docx)
        # The source can use literal double quotes inside a single-quoted
        # attribute. Replay must escape each quote to six bytes.
        quotes = '"' * 174_763
        for tag in ("tblCaption", "tblDescription"):
            table = (
                f"<w:tbl><w:tblPr><w:{tag} w:val='{quotes}'/></w:tblPr><w:tblGrid/>"
                "<w:tr><w:tc><w:p><w:r><w:t>Retained</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            )
            data = io.BytesIO()
            with zipfile.ZipFile(io.BytesIO(blank.to_bytes())) as src, zipfile.ZipFile(data, "w") as dst:
                for name in src.namelist():
                    part = src.read(name)
                    if name == "word/document.xml":
                        part = part.replace(b"<w:body>", b"<w:body>" + table.encode())
                    dst.writestr(name, part)
            source = L.open_bytes(data.getvalue())
            with self.assertRaises(L.LitchiError) as raised:
                source.dump(strict=True)
            self.assertEqual(raised.exception.code, ErrorCode.UnsupportedProperty)
            replay = blank.batch(source.dump()).file
            self.assertIn("Retained", L.open_bytes(replay.to_bytes()).text())

    def test_strict_docx_dump_checks_the_replay_template_for_run_attributes(self) -> None:
        # A bare document keeps the four-byte tab reference. Replaying the
        # same value onto the default template expands that reference by one.
        blank = L.create(FileFormat.Docx)
        data = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(blank.to_bytes())) as src, zipfile.ZipFile(data, "w") as dst:
            for name in src.namelist():
                part = src.read(name)
                if name == "word/document.xml":
                    part = (
                        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                        b'<w:body><w:p><w:r><w:t>Retained</w:t></w:r></w:p></w:body></w:document>'
                    )
                dst.writestr(name, part)
        path = "/body/p[1]/r[1]"
        value = "x" * 1_048_571 + "\tZ"
        for key in ("font.ascii", "lang.latin"):
            source = L.open_bytes(data.getvalue()).set(path, {key: value, "bold": True})
            saved = L.open_bytes(source.to_bytes())
            self.assertEqual(saved.get(path)["format"][key], value)
            with self.assertRaises(L.LitchiError) as raised:
                saved.dump(strict=True)
            self.assertEqual(raised.exception.code, ErrorCode.UnsupportedProperty)
            replay = blank.batch(saved.dump()).file
            reopened = L.open_bytes(replay.to_bytes())
            self.assertEqual(reopened.text(), "Retained")
            formatting = reopened.get(path)["format"]
            self.assertNotIn(key, formatting)
            self.assertTrue(formatting["bold"])

    def test_strict_docx_dump_keeps_values_shortened_by_the_replay_projection(self) -> None:
        blank = L.create(FileFormat.Docx)
        doc = blank.batch([{"command": "add", "parent": "/body", "type": "paragraph",
                            "props": {"text": "Retained"}}]).file
        path = "/body/p[1]/r[1]"
        # The serializer escapes > to four bytes. The template's compatibility
        # projection presents one byte to the block reader.
        value = ">" * 262_145
        for key in ("font.ascii", "font.ea", "lang.latin", "lang.cs"):
            source = doc.set(path, {key: value})
            commands = source.dump(strict=True)
            replay = blank.batch(commands).file
            saved = L.open_bytes(replay.to_bytes())
            self.assertEqual(saved.get(path)["format"][key], value)
            self.assertEqual(saved.dump(strict=True), commands)

    def test_docx_dump_limits_serialized_font_and_language_tags(self) -> None:
        blank = L.create(FileFormat.Docx)
        path = "/body/p[1]/r[1]"

        def authored(tag: str) -> File:
            data = io.BytesIO()
            run = f"<w:p><w:r><w:rPr>{tag}<w:b/></w:rPr><w:t>Keep</w:t></w:r></w:p>"
            with zipfile.ZipFile(io.BytesIO(blank.to_bytes())) as src, zipfile.ZipFile(data, "w") as dst:
                for name in src.namelist():
                    part = src.read(name)
                    if name == "word/document.xml":
                        part = part.replace(b"<w:body>", b"<w:body>" + run.encode())
                    dst.writestr(name, part)
            return L.open_bytes(data.getvalue())

        def check_omission(tag: str, key: str) -> None:
            source = authored(tag)
            self.assertIn(key, source.get(path)["format"])
            with self.assertRaises(L.LitchiError) as raised:
                source.dump(strict=True)
            self.assertEqual(raised.exception.code, ErrorCode.UnsupportedProperty)
            replay = L.open_bytes(blank.batch(source.dump()).file.to_bytes())
            self.assertEqual(replay.text(), "Keep")
            self.assertTrue(replay.get(path)["format"]["bold"])
            self.assertNotIn(key, replay.get(path)["format"])

        for key, pattern in (
            ("font.ascii", '<w:rFonts w:ascii="{}"/>'),
            ("lang.latin", '<w:lang w:val="{}"/>'),
            ("font.latin", '<w:rFonts w:ascii="{0}" w:hAnsi="{0}"/>'),
        ):
            # The Latin shorthand duplicates its value in the same tag.
            slots = 2 if key == "font.latin" else 1
            available = (4_194_304 - len(pattern.format(""))) // slots
            value = ">" * (available // 4) + "a" * (available % 4)
            saved = blank.batch(authored(pattern.format(value)).dump(strict=True)).file.to_bytes()
            self.assertEqual(L.open_bytes(saved).get(path)["format"][key], value)
            check_omission(pattern.format(value + "x"), key)

        # Individually admissible attributes can overflow together.
        quotes = '"' * 174_761
        attrs = " ".join(
            f"w:{name}='{quotes}{index}'"
            for index, name in enumerate(("ascii", "hAnsi", "eastAsia", "cs"))
        )
        check_omission(f"<w:rFonts {attrs}/>", "font.cs")

    def test_strict_and_refused(self) -> None:
        with self.assertRaises(L.UnsupportedError) as raised:
            L.create(FileFormat.Odg).dump()
        self.assertEqual(raised.exception.code, ErrorCode.UnsupportedCapability)
        # A document whose dump skips nothing passes strict.
        L.create(FileFormat.Docx).dump(strict=True)


class RawTests(unittest.TestCase):
    def test_parts_and_raw(self) -> None:
        file = L.create(FileFormat.Docx)
        parts = file.parts()
        self.assertEqual({type(part) for part in parts}, {PartInfo})
        self.assertTrue(any(part.name == "/word/document.xml" for part in parts))
        document = next(part for part in parts if part.name == "/word/document.xml")
        self.assertIn("wordprocessingml.document.main", document.content_type)
        xml = file.raw("/document")
        self.assertIsInstance(xml, bytes)
        self.assertIn(b"<w:body", xml)
        with self.assertRaises(L.PathError):
            file.raw("/nothing")
        with self.assertRaises(L.UnsupportedError):
            L.create(FileFormat.Rtf).raw("/document")

    def test_raw_set_and_add_part(self) -> None:
        file = L.create(FileFormat.Docx)
        before = file.to_bytes()
        commit = file.raw_set(
            "/document", "//w:body", RawAction.Prepend, "<w:p><w:r><w:t>Raw</w:t></w:r></w:p>"
        )
        self.assertIsInstance(commit.value, RawSetResult)
        self.assertEqual(commit.value.matched, 1)
        # Raw edits are not transaction steps: no patch.
        self.assertIsNone(commit.patch)
        self.assertEqual(commit.file.text().strip(), "Raw")
        self.assertEqual(file.to_bytes(), before)
        with self.assertRaises(L.PathError) as raised:
            file.raw_set("/document", "//w:tbl", RawAction.Remove)
        self.assertEqual(raised.exception.code, ErrorCode.ZeroMatches)
        with self.assertRaises(L.PropertyError):
            file.raw_set("/document", "//w:body", typing.cast(RawAction, "prepend"), "<w:p/>")

        added = file.add_part("/document", PartType.Header)
        self.assertIsInstance(added.value, AddedPart)
        self.assertEqual(added.value.part, "/word/header1.xml")
        self.assertIsNone(added.patch)
        self.assertTrue(added.value.relationship_id.startswith("rId"))
        self.assertIn(b"<w:hdr", added.file.raw("/header[1]"))
        custom = file.add_part(
            "/",
            content_type="application/xml",
            relationship="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
            data=b"<root/>",
            name="/customXml/item9.xml",
        )
        self.assertEqual(custom.file.raw("/customXml/item9.xml"), b"<root/>")
        with self.assertRaises(L.PropertyError):
            file.add_part(
                "/",
                content_type="application/xml",
                relationship=typing.cast(str, None),
                data=typing.cast(bytes, None),
                name=typing.cast(str, None),
            )

    def test_validate(self) -> None:
        report = L.create(FileFormat.Xlsx).validate()
        self.assertEqual(violations(report, Validation), [])
        self.assertTrue(report["valid"])
        self.assertEqual(report["format"], "xlsx")
        kinds = (FileFormat.Doc, FileFormat.Xls, FileFormat.Ppt, FileFormat.Rtf, FileFormat.Odt)
        for kind in kinds:
            with self.subTest(kind=kind):
                self.assertTrue(L.create(kind).validate()["valid"])


if __name__ == "__main__":
    unittest.main()
