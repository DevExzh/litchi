"""FileFormat values, detection functions, RGBColor and Length.

Contract tier: keep these green. The bindings fixed the FileFormat vocabulary drift
(Odb mapped to Doc, the 14-of-21 stub); test_known_drift.py keeps the fixed
pairs' intended halves (D1, D2, D3).
"""

from __future__ import annotations

import enum
import os
import tempfile
import unittest
from pathlib import Path
from typing import cast

from _support import L, RUNTIME_FORMAT_NAMES, fixture, read_fixture
from litchi_py import FileFormat as FF

#: (fixture, expected FileFormat name). Covers every format a Python opener
#: accepts, the ODF variants that are detected but not opened, and flat ODF.
DETECTION_CASES = (
    ("ooxml/docx/Hyperlink.docx", "Docx"),
    ("ole/doc/NoHeadFoot.doc", "Doc"),
    ("rtf/testStyles.rtf", "Rtf"),
    ("odf/corpus/writer-table.odt", "Odt"),
    ("iwork/pages/basic.pages", "Pages"),
    ("ooxml/pptx/sample.pptx", "Pptx"),
    ("odf/odp/tdf169979.odp", "Odp"),
    ("iwork/keynote/basic.key", "Keynote"),
    ("ooxml/xlsx/SimpleNormal.xlsx", "Xlsx"),
    ("ooxml/xlsb/sample.xlsb", "Xlsb"),
    ("odf/corpus/calc-two-sheets.ods", "Ods"),
    ("iwork/numbers/basic.numbers", "Numbers"),
    # Legacy PowerPoint and Excel, accepted since the bindings enabled them (B1).
    ("ole/ppt/SampleShow.ppt", "Ppt"),
    ("ole/xls/Simple.xls", "Xls"),
    # Detected, but no Python opener reads them (test_errors.py).
    ("libreoffice-core/desktop/qa/data/BlankDrawDocument.odg", "Odg"),
    ("odf/odc-producer-evidence/odfdom-created.odc", "Odc"),
    ("odf/native-resave/source/font-styles.odf", "Odf"),
    ("libreoffice-core/sw/qa/extras/odfexport/data/tdf121119.odm", "Odm"),
    ("libreoffice-core/dbaccess/qa/unit/data/tdf132924.odb", "Odb"),
    # Flat (single-XML) ODF is classified as its packaged sibling.
    ("odf/odt/form-controls.fodt", "Odt"),
    ("odf/ods/grid-padding.fods", "Ods"),
    ("odf/drawing/multicolor-gradient.fodp", "Odp"),
    ("odf/drawing/hatch-angles.fodg", "Odg"),
)


class FileFormatTests(unittest.TestCase):
    def test_runtime_variant_names(self) -> None:
        # All 21 core variants (Odb included; drift D1).
        self.assertIn(enum.Enum, FF.__mro__)
        self.assertEqual({member.name for member in FF}, set(RUNTIME_FORMAT_NAMES))

    def test_names_values_and_repr(self) -> None:
        for name in RUNTIME_FORMAT_NAMES:
            value = FF[name]
            self.assertIsInstance(value, FF)
            self.assertEqual(value.name, name)
            self.assertEqual(value.value, name.lower())
            self.assertIs(FF(name.lower()), value)
            self.assertEqual(str(value), f"FileFormat.{name}")
            self.assertEqual(repr(value), f"<FileFormat.{name}: {name.lower()!r}>")

    def test_equality_and_hashing(self) -> None:
        self.assertEqual(FF.Docx, FF.Docx)
        self.assertNotEqual(FF.Docx, FF.Doc)
        values = [FF[name] for name in RUNTIME_FORMAT_NAMES]
        self.assertEqual(len(set(values)), len(RUNTIME_FORMAT_NAMES))
        detected = L.detect_file_format(fixture("ooxml/docx/Hyperlink.docx"))
        self.assertEqual(detected, FF.Docx)
        assert detected is not None
        self.assertEqual({FF.Docx: "word"}[detected], "word")
        self.assertIn(detected, {FF.Docx, FF.Xlsx})

    def test_values_are_distinct(self) -> None:
        values = {member.value for member in FF}
        self.assertEqual(len(values), len(RUNTIME_FORMAT_NAMES))

    def test_parse_takes_values_names_and_extensions(self) -> None:
        for text, expected in (
            ("docx", FF.Docx),
            ("Docx", FF.Docx),
            (".DOCX", FF.Docx),
            (".key", FF.Keynote),
            ("keynote", FF.Keynote),
            (" xlsb ", FF.Xlsb),
        ):
            with self.subTest(text=text):
                self.assertIs(FF.parse(text), expected)

    def test_parse_refuses_unknown_names(self) -> None:
        for text in ("", "docxx", "word", ".", "pdf"):
            with self.subTest(text=text):
                with self.assertRaises(L.PropertyError) as caught:
                    FF.parse(text)
                self.assertIs(caught.exception.code, L.ErrorCode.InvalidArgument)
                self.assertIsNotNone(caught.exception.suggestion)


class DetectionTests(unittest.TestCase):
    def test_detect_from_path(self) -> None:
        for relative, expected in DETECTION_CASES:
            with self.subTest(fixture=relative):
                path = fixture(relative)
                self.assertEqual(L.detect_file_format(path), FF[expected])
                self.assertEqual(L.detect_file_format(Path(path)), FF[expected])

    def test_detect_from_bytes(self) -> None:
        for relative, expected in DETECTION_CASES:
            with self.subTest(fixture=relative):
                self.assertEqual(
                    L.detect_file_format_from_bytes(read_fixture(relative)), FF[expected]
                )

    def test_keyword_arguments(self) -> None:
        path = fixture("ooxml/pptx/sample.pptx")
        self.assertEqual(L.detect_file_format(path=path), FF.Pptx)
        self.assertEqual(L.detect_file_format_from_bytes(data=read_fixture("ooxml/pptx/sample.pptx")), FF.Pptx)

    def test_detection_is_content_based(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            disguised = os.path.join(directory, "spreadsheet.xlsx")
            with open(disguised, "wb") as handle:
                handle.write(read_fixture("ooxml/docx/Hyperlink.docx"))
            self.assertEqual(L.detect_file_format(disguised), FF.Docx)
            text_as_docx = os.path.join(directory, "letter.docx")
            with open(text_as_docx, "w", encoding="utf-8") as handle:
                handle.write("plain text with an Office extension\n")
            self.assertIsNone(L.detect_file_format(text_as_docx))

    def test_unrecognised_input_returns_none(self) -> None:
        self.assertIsNone(L.detect_file_format_from_bytes(b""))
        self.assertIsNone(L.detect_file_format_from_bytes(b"PK\x03\x04"))
        self.assertIsNone(L.detect_file_format_from_bytes(b"plain text\n" * 20))
        self.assertIsNone(L.detect_file_format_from_bytes(bytes(range(256)) * 4))
        with tempfile.TemporaryDirectory() as directory:
            # Path detection reports None, it does not raise, for unreadable paths.
            self.assertIsNone(L.detect_file_format(os.path.join(directory, "missing.docx")))
            self.assertIsNone(L.detect_file_format(directory))

    def test_argument_types(self) -> None:
        # Deliberately mistyped arguments: cast to the declared type.
        with self.assertRaises(TypeError):
            L.detect_file_format(cast(str, None))
        with self.assertRaises(TypeError):
            L.detect_file_format(cast(str, 42))
        with self.assertRaises(TypeError):
            L.detect_file_format_from_bytes(cast(bytes, "PK\x03\x04 is text, not bytes"))
        with self.assertRaises(TypeError):
            L.detect_file_format_from_bytes(cast(bytes, None))


class RGBColorTests(unittest.TestCase):
    def test_components(self) -> None:
        color = L.RGBColor(31, 78, 121)
        self.assertEqual((color.r, color.g, color.b), (31, 78, 121))
        keyword = L.RGBColor(r=0, g=128, b=255)
        self.assertEqual((keyword.r, keyword.g, keyword.b), (0, 128, 255))

    def test_str_and_repr(self) -> None:
        color = L.RGBColor(31, 78, 121)
        self.assertEqual(str(color), "RGB(31, 78, 121)")
        self.assertEqual(repr(color), "RGBColor(31, 78, 121)")

    def test_rejects_out_of_range_and_non_integers(self) -> None:
        for components in ((256, 0, 0), (0, -1, 0)):
            with self.assertRaises(L.PropertyError) as caught:
                L.RGBColor(*components)
            self.assertIs(caught.exception.code, L.ErrorCode.InvalidArgument)
        wrong: tuple[tuple[object, int, int], ...] = ((1.5, 0, 0), ("1", 0, 0))
        for mistyped in wrong:
            with self.assertRaises(TypeError):
                L.RGBColor(*cast("tuple[int, int, int]", mistyped))


class LengthTests(unittest.TestCase):
    def test_conversions(self) -> None:
        for length in (
            L.Length.from_emus(914400),
            L.Length.from_points(72.0),
            L.Length.from_inches(1.0),
            L.Length.from_emus(emus=914400),
            L.Length.from_points(points=72.0),
            L.Length.from_inches(inches=1.0),
        ):
            self.assertEqual(length.to_emus(), 914400)
            self.assertEqual(length.to_points(), 72.0)
            self.assertEqual(length.to_inches(), 1.0)
        self.assertEqual(L.Length.from_points(12).to_emus(), 152400)
        self.assertEqual(L.Length.from_emus(12700).to_points(), 1.0)
        self.assertEqual(L.Length.from_inches(0.5).to_emus(), 457200)
        self.assertEqual(L.Length.from_emus(-914400).to_inches(), -1.0)

    def test_str_and_repr(self) -> None:
        self.assertEqual(str(L.Length.from_points(72)), "72.00 pt")
        self.assertEqual(repr(L.Length.from_points(72)), "Length(914400 EMUs)")
        self.assertEqual(str(L.Length.from_points(0.1)), "0.10 pt")

    def test_argument_types(self) -> None:
        with self.assertRaises(TypeError):
            L.Length.from_emus(cast(int, 1.5))
        with self.assertRaises(L.PropertyError) as caught:
            L.Length.from_emus(2**63)
        self.assertIs(caught.exception.code, L.ErrorCode.InvalidArgument)


if __name__ == "__main__":
    unittest.main()
