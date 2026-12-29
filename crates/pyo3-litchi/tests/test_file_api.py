"""The unified read API: ``litchi_py.open``/``open_bytes`` and ``File``.

Oracles, strongest first:

* **Rust goldens.** A node view dict must equal the Rust node view's JSON:
  the golden files of ``crates/litchi-ops/tests/golden/node_view/`` for
  real fixtures. The comparison is made after ``json.dumps``, so member
  order counts too. ``capabilities()`` must equal
  ``crates/litchi-ops/tests/golden/capabilities/<format>.json``, apart from
  ``retainsSource``, which only a file's report carries.
* **Round trips.** Following a listed node's ``path`` reproduces its local
  properties. Direct DOCX reads can also show inherited formatting.
* **Facts of real fixtures** under ``test-data/``: paths, counts, texts.

DOCX, XLSX, PPTX, XLSB, DOC, XLS, PPT and RTF have unified readers; ODT,
ODS and ODP refuse with ``unsupported_capability`` naming the follow-up
(``test_reads_agree_with_the_report_for_every_format``). The write verbs are
tested in test_write_api.py; the cross-thread and GIL tests are in
test_threads.py.
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import typing
import unittest
import warnings
from collections.abc import Callable, Iterator
from pathlib import Path
from types import EllipsisType
from typing import cast

import typing_extensions
from _support import (
    TEST_DATA,
    L,
    copy_fixture,
    fixture,
    golden,
    modify_in_place,
    read_fixture,
)
from _typecheck import violations
from litchi_py import ErrorCode, File, FileFormat, LitchiError, ViewMode
from litchi_py.types import (
    Capabilities,
    DocumentStatsView,
    Metadata,
    NodeView,
    Schema,
    SheetsOutlineView,
    SheetsTextView,
    Support,
)
from litchi_py.vocabulary import ElementKindName, PropertyKey

C = ErrorCode

HYPERLINK = "ooxml/docx/Hyperlink.docx"
DRAWING = "ooxml/docx/drawing.docx"
SIMPLE = "ooxml/xlsx/SimpleNormal.xlsx"
TABLES = "ooxml/xlsx/ExcelTables.xlsx"
PPTX = "ooxml/pptx/sample.pptx"
SIGNED_DOCX = "poi/test-data/xmldsign/hello-world-signed.docx"
SIGNED_XLSX = "poi/test-data/xmldsign/hello-world-signed.xlsx"
LOCKED = (
    ("ole/doc/PasswordProtected.doc", FileFormat.Doc),
    ("ole/xls/password.xls", FileFormat.Xls),
)

#: The node view members, in OfficeCLI's order; the second set may be absent.
MEMBERS = ("path", "type", "text", "preview", "style", "childCount", "format", "children")
OPTIONAL_MEMBERS = {"text", "preview", "style", "childCount"}

#: One fixture per format ``litchi::File`` holds.
FORMATS = (
    (HYPERLINK, FileFormat.Docx),
    (SIMPLE, FileFormat.Xlsx),
    (PPTX, FileFormat.Pptx),
    ("ooxml/xlsb/sample.xlsb", FileFormat.Xlsb),
    ("ole/doc/NoHeadFoot.doc", FileFormat.Doc),
    ("ole/xls/Simple.xls", FileFormat.Xls),
    ("ole/ppt/SampleShow.ppt", FileFormat.Ppt),
    ("rtf/testStyles.rtf", FileFormat.Rtf),
    ("odf/corpus/writer-table.odt", FileFormat.Odt),
    ("odf/corpus/calc-two-sheets.ods", FileFormat.Ods),
    ("odf/odp/tdf169979.odp", FileFormat.Odp),
)

#: Python suggestion of a document_protected error (the bindings cannot unlock).
PROTECTED_SUGGESTION = (
    "remove the password in the application that created the file; "
    "litchi_py cannot unlock encrypted documents yet"
)


def open_fixture(relative: str) -> File:
    return L.open(fixture(relative))


def raised(call: Callable[[], object]) -> LitchiError:
    """The LitchiError ``call`` raises; fails the test when it returns."""
    try:
        result = call()
    except LitchiError as error:
        return error
    raise AssertionError(f"expected an exception, got {result!r}")


def walk(view: NodeView) -> Iterator[NodeView]:
    """``view`` and every view below it, depth first."""
    yield view
    for child in view["children"]:
        yield from walk(child)


def optional_keys(typed_dict: type) -> set[str]:
    """The ``NotRequired`` keys of a TypedDict of litchi_py.types."""
    hints = typing.get_type_hints(typed_dict, include_extras=True)
    return {
        key
        for key, hint in hints.items()
        if typing_extensions.get_origin(hint) is typing_extensions.NotRequired
    }


class ErrorAssertions(unittest.TestCase):
    def assertError(
        self,
        error: LitchiError,
        cls: type[LitchiError],
        code: ErrorCode,
        suggestion: str | None | EllipsisType = ...,
    ) -> None:
        self.assertIs(type(error), cls, repr(error))
        self.assertIs(error.code, code)
        if not isinstance(suggestion, EllipsisType):
            self.assertEqual(error.suggestion, suggestion)


# ---------------------------------------------------------------------------
# Opening
# ---------------------------------------------------------------------------


class OpenTests(ErrorAssertions):
    def test_markdown_break_style(self) -> None:
        file = L.open_bytes(br"{\rtf1 A\line B\par C}")
        self.assertEqual(file.to_markdown(), "A\nB\n\nC\n\n")
        self.assertEqual(file.to_markdown(hard_breaks=True), "A\\\nB\n\nC\n\n")

    def test_open_accepts_str_pathlib_and_keyword(self) -> None:
        path = fixture(HYPERLINK)
        for file in (L.open(path), L.open(Path(path)), L.open(path=path)):
            self.assertIsInstance(file, L.File)
            self.assertIs(file.format, FileFormat.Docx)
            self.assertEqual(file.get("/body/p[1]").get("text"), "Following is a hyperlink.")

    def test_open_bytes_reads_like_open(self) -> None:
        data = read_fixture(SIMPLE)
        for file in (L.open_bytes(data), L.open_bytes(data=data)):
            self.assertIs(file.format, FileFormat.Xlsx)
            self.assertEqual(file.get("/Sheet1", 2), open_fixture(SIMPLE).get("/Sheet1", 2))
            self.assertEqual(file.view(ViewMode.Text), open_fixture(SIMPLE).view(ViewMode.Text))

    def test_open_bytes_takes_bytes_only(self) -> None:
        for argument in ("text", None, 42):
            with self.subTest(argument=argument), self.assertRaises(TypeError):
                L.open_bytes(cast(bytes, argument))

    def test_every_format_file_holds_opens(self) -> None:
        for relative, format in FORMATS:
            with self.subTest(fixture=relative):
                file = open_fixture(relative)
                self.assertIs(file.format, format)
                self.assertEqual(repr(file), f"<File: {format.name}>")
                self.assertIsInstance(file.text(), str)

    @unittest.skipUnless(hasattr(os, "mkfifo"), "requires Unix FIFOs")
    def test_fifo_without_a_writer(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "input.pages")
            os.mkfifo(path)
            probe = """
import sys
import litchi_py as litchi
try:
    litchi.open(sys.argv[1])
except litchi.IoError as error:
    assert error.code == litchi.ErrorCode.IoError
else:
    raise AssertionError("opened a FIFO")
"""
            subprocess.run([sys.executable, "-c", probe, path], check=True, timeout=5)

    def test_unreadable_and_foreign_inputs(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            missing = os.path.join(directory, "missing.docx")
            self.assertError(raised(lambda: L.open(missing)), L.IoError, C.FileNotFound)
            self.assertError(raised(lambda: L.open(directory)), L.IoError, C.IoError)
            plain = os.path.join(directory, "notes.txt")
            with open(plain, "wb") as handle:
                handle.write(b"plain text, not an office file\n" * 8)
            truncated = os.path.join(directory, "truncated.docx")
            docx = read_fixture(HYPERLINK)
            with open(truncated, "wb") as handle:
                handle.write(docx[: len(docx) // 2])
            for call in (lambda: L.open(plain), lambda: L.open_bytes(b"plain text")):
                error = raised(call)
                self.assertError(error, L.UnsupportedError, C.UnsupportedFormat, None)
                self.assertEqual(error.message, "not a recognized Office file")
            self.assertError(raised(lambda: L.open(truncated)), L.CorruptFileError, C.CorruptFile)
        self.assertError(
            raised(lambda: L.open(fixture("odf/flat/minimal-formula.fodf"))),
            L.UnsupportedError,
            C.UnsupportedCapability,
        )

    def test_every_odf_format_opens_as_a_file(self) -> None:
        # The remaining ODF formats have File variants.
        for relative, name in (
            ("libreoffice-core/desktop/qa/data/BlankDrawDocument.odg", FileFormat.Odg),
            ("odf/odc-producer-evidence/odfdom-created.odc", FileFormat.Odc),
            ("odf/native-resave/source/font-styles.odf", FileFormat.Odf),
            ("libreoffice-core/sw/qa/extras/odfexport/data/tdf121119.odm", FileFormat.Odm),
            ("libreoffice-core/dbaccess/qa/unit/data/tdf132924.odb", FileFormat.Odb),
        ):
            with self.subTest(fixture=relative):
                file = open_fixture(relative)
                self.assertIs(file.format, name)
                self.assertEqual(file.get("/", 0)["path"], "/")

    def test_iwork_packages_open_as_files(self) -> None:
        # litchi::File holds Apple iWork.
        for relative, name, path, text in (
            ("iwork/pages/basic.pages", FileFormat.Pages, "/body/p[1]", "Litchi native Pages fixture"),
            (
                "iwork/keynote/basic.key",
                FileFormat.Keynote,
                "/slide[1]/placeholder[title]",
                "Litchi native Keynote fixture",
            ),
            (
                "iwork/numbers/basic.numbers",
                FileFormat.Numbers,
                "/sheet[1]/table[1]/B2",
                "Litchi native Numbers fixture",
            ),
        ):
            with self.subTest(fixture=relative):
                file = open_fixture(relative)
                self.assertIs(file.format, name)
                self.assertEqual(file.get(path, 0).get("text"), text)
                self.assertEqual(file.to_bytes(), read_fixture(relative))

    def test_iwork_package_directories_open_and_save_back_in_place(self) -> None:
        # Every iWork leaf converts the
        # app-authored directory to its single-file form; the directory is
        # the origin, so save() writes the bundle back.
        for relative, single, name, path in (
            ("iwork/directory/pages/basic.pages", "iwork/pages/basic.pages", FileFormat.Pages,
             "/body/p[1]"),
            ("iwork/directory/keynote/basic.key", "iwork/keynote/basic.key", FileFormat.Keynote,
             "/slide[1]/placeholder[title]"),
            ("iwork/directory/numbers/basic.numbers", "iwork/numbers/basic.numbers",
             FileFormat.Numbers, "/sheet[1]/table[1]/B2"),
        ):
            with self.subTest(fixture=relative):
                directory = TEST_DATA / relative
                self.assertTrue(directory.is_dir(), directory)
                file = L.open(str(directory))
                self.assertIs(file.format, name)
                self.assertEqual(
                    file.get(path, 0).get("text"), open_fixture(single).get(path, 0).get("text")
                )
                with tempfile.TemporaryDirectory() as temp:
                    copy = os.path.join(temp, os.path.basename(relative))
                    shutil.copytree(directory, copy)
                    key: PropertyKey = "value" if name is FileFormat.Numbers else "text"
                    edited = L.open(copy).set(path, {key: "Saved in place"})
                    edited.save()
                    self.assertTrue(os.path.isfile(os.path.join(copy, "Index.zip")))
                    self.assertEqual(L.open(copy).get(path, 0).get("text"), "Saved in place")

    def test_open_takes_a_path(self) -> None:
        for argument in (None, 42, [fixture(HYPERLINK)]):
            with self.subTest(argument=argument), self.assertRaises(TypeError):
                L.open(cast(str, argument))


# ---------------------------------------------------------------------------
# Node views: get and find
# ---------------------------------------------------------------------------


class NodeViewGoldenTests(unittest.TestCase):
    """Dicts built from the node view's accessors equal the Rust JSON."""

    def assertSameView(self, actual: object, expected: object) -> None:
        self.assertEqual(actual, expected)
        # Member order and JSON types too (True is not 1, 1 is not 1.0).
        self.assertEqual(json.dumps(actual), json.dumps(expected))

    def test_docx_fixtures(self) -> None:
        cases = (
            (DRAWING, "/body/p[10]", "docx/drawing_paragraph.json"),
            (DRAWING, "/body/tbl[1]", "docx/drawing_table.json"),
        )
        for relative, path, expected in cases:
            with self.subTest(fixture=relative, path=path):
                file = open_fixture(relative)
                self.assertSameView(file.get(path), golden(f"node_view/{expected}"))
                self.assertSameView(file.find(path), golden(f"node_view/{expected}"))

    def test_docx_stories_are_read(self) -> None:
        # Headers and notes used to be listed gaps.
        cases: tuple[tuple[str, str, ElementKindName, str], ...] = (
            ("ooxml/docx/headerFooter.docx", "/header[@type=default]", "header", "/header[2]"),
            ("ooxml/docx/footnotes.docx", "/footnote[1]", "footnote", "/footnotes/footnote[1]"),
        )
        for relative, path, element, canonical in cases:
            with self.subTest(path=path):
                file = open_fixture(relative)
                node = file.get(path)
                self.assertEqual(node["type"], element)
                self.assertEqual(node["path"], canonical)
                self.assertTrue(node.get("text"))
                elements = {entry["element"]: entry for entry in file.capabilities()["elements"]}
                operations = elements[element]["operations"]
                for verb in ("get", "set", "add", "remove"):
                    self.assertTrue(operations[verb], verb)

    def test_docx_comments_are_read(self) -> None:
        file = open_fixture("ooxml/docx/comment.docx")
        comments = file.get("/comments")
        self.assertEqual(comments["type"], "comments")
        self.assertEqual(comments.get("childCount"), 1)
        comment = file.get("/comments/comment[1]")
        self.assertEqual(comment["format"]["author"], "Unbekannter Autor")
        # Three paragraphs, the middle one empty, one per line.
        self.assertEqual(comment.get("text"), "This is the first line\n\nThis is the second line")

    def test_xlsx_fixtures(self) -> None:
        cases = (
            (
                TABLES,
                ["/", "/ExcelTable", "/ExcelTable/table[1]", "/ExcelTable/C2", "/namedrange[2]"],
                "xlsx/fixture_excel_tables.json",
            ),
            (
                "ooxml/xlsx/table-sample.xlsx",
                ["/Tabelle1/table[1]", "/Tabelle1/G5"],
                "xlsx/fixture_table_sample.json",
            ),
        )
        for relative, paths, expected in cases:
            with self.subTest(fixture=relative):
                file = open_fixture(relative)
                self.assertSameView([file.get(path) for path in paths], golden(f"node_view/{expected}"))


class NodeViewTests(ErrorAssertions):
    def test_members_types_and_order(self) -> None:
        views = [
            open_fixture(DRAWING).get("/body", 2, max_nodes=10_000),
            open_fixture(TABLES).get("/", 2),
            open_fixture(SIMPLE).get("/Sheet Number 2", 2),
        ]
        seen: set[type] = set()
        for view in (node for top in views for node in walk(top)):
            keys = list(view)
            self.assertEqual(keys, [key for key in MEMBERS if key in view], keys)
            self.assertTrue(set(MEMBERS) - OPTIONAL_MEMBERS <= set(keys), keys)
            self.assertIsInstance(view["path"], str)
            self.assertIsInstance(view["type"], str)
            for key in ("text", "preview", "style"):
                self.assertIsInstance(view.get(key, ""), str)
            if "childCount" in view:
                self.assertIs(type(view.get("childCount")), int)
            self.assertIsInstance(view["format"], dict)
            for key, value in view["format"].items():
                self.assertIsInstance(key, str)
                self.assertIn(type(value), (bool, int, float, str, type(None)), (key, value))
                seen.add(type(value))
            self.assertIsInstance(view["children"], list)
        self.assertTrue({bool, int, str} <= seen, seen)

    def test_typed_dict_matches_the_members(self) -> None:
        self.assertEqual(list(typing.get_type_hints(NodeView)), list(MEMBERS))
        self.assertEqual(optional_keys(NodeView), OPTIONAL_MEMBERS)
        view = open_fixture(DRAWING).get("/body", 2, max_nodes=10_000)
        self.assertEqual(violations(view, NodeView), [])

    def test_format_values_keep_their_json_types(self) -> None:
        paragraph = open_fixture(DRAWING).get("/body/p[10]", 0)["format"]
        self.assertEqual(paragraph["spaceAfter"], "12pt")  # a length, as text
        self.assertIs(paragraph["spaceAfterAuto"], False)
        table = open_fixture(DRAWING).get("/body/tbl[1]", 0)["format"]
        self.assertIs(type(table["cellSpacing"]), int)
        excel_table = open_fixture(TABLES).get("/ExcelTable/table[1]")["format"]
        self.assertIs(excel_table["bandedRows"], True)
        self.assertEqual(open_fixture(SIMPLE).get("/", 0)["format"]["activeTab"], 1)

    def test_depth(self) -> None:
        file = open_fixture(HYPERLINK)
        flat = file.get("/body", 0)
        self.assertEqual((flat.get("childCount"), flat["children"]), (3, []))
        one = file.get("/body")
        self.assertEqual(one, file.get("/body", 1))
        self.assertEqual(
            [child["path"] for child in one["children"]],
            ["/body/p[1]", "/body/p[2]", "/body/section[1]"],
        )
        self.assertTrue(all(child["children"] == [] for child in one["children"]))
        two = file.get("/body", depth=2)
        self.assertEqual(two["children"][1]["children"][0]["path"], "/body/p[2]/r[1]")
        self.assertEqual(two["children"][1]["children"][0]["format"], {"rStyle": "Hyperlink"})
        # Depth is clamped at 64, as in Rust.
        self.assertEqual(file.get("/", depth=10**6), file.get("/", depth=64))

    def test_child_paths_resolve_to_equal_views(self) -> None:
        for relative, path in ((DRAWING, "/body"), (DRAWING, "/body/tbl[2]"), (SIMPLE, "/"), (TABLES, "/ExcelTable")):
            file = open_fixture(relative)
            parent = file.get(path, 2, max_nodes=10_000)
            for child in parent["children"]:
                with self.subTest(fixture=relative, path=child["path"]):
                    direct = file.get(child["path"], 1)
                    if relative == DRAWING and child["type"] == "paragraph":
                        # Only a directly addressed paragraph resolves inherited formatting.
                        local = file.get(child["path"], 0)["format"]
                        self.assertEqual(child["format"], local)
                        self.assertEqual(
                            {k: v for k, v in direct["format"].items() if not k.startswith("effective.")},
                            local,
                        )
                        direct["format"] = local
                    self.assertEqual(direct, child)

    def test_find(self) -> None:
        file = open_fixture(HYPERLINK)
        self.assertEqual(file.find("/body/p[2]"), file.get("/body/p[2]"))
        self.assertIsNone(file.find("/body/p[99]"))
        self.assertIsNone(open_fixture(SIMPLE).find("/NoSuchSheet/A1"))
        self.assertError(raised(lambda: file.find("/body/p[")), L.PathError, C.InvalidPath)
        self.assertError(raised(lambda: file.find("/slide[1]")), L.PathError, C.UnsupportedPath)

    def test_workbook_paths(self) -> None:
        file = open_fixture(SIMPLE)
        cell = file.get("/Sheet1/A1")
        self.assertEqual(
            cell,
            {
                "path": "/sheet[1]/A1",
                "type": "cell",
                "text": "test",
                "preview": "A1",
                "childCount": 0,
                # The formatted display follows the value and number format.
                "format": {"type": "SharedString", "display": "test"},
                "children": [],
            },
        )
        self.assertEqual(file.get("Sheet1!A1"), cell)
        self.assertEqual(file.get("/sheet[1]/A1"), cell)
        formula = file.get("/Sheet Number 2/A7")["format"]
        self.assertEqual((formula["formula"], formula["cachedValue"]), ("SUM(A3:D3)", "10"))
        # A coordinate with nothing stored is a cell, not a miss.
        self.assertEqual(file.get("/Sheet1/Z99").get("text"), "(empty)")
        row = file.get("/Sheet1/row[1]")
        self.assertEqual([cell["path"] for cell in row["children"]], ["/sheet[1]/A1", "/sheet[1]/C1"])

    def test_dense_ranges(self) -> None:
        file = open_fixture(SIMPLE)
        sparse = file.get("/Sheet Number 2/A1:B3")
        self.assertEqual(sparse.get("childCount"), 4)
        dense = file.get("/Sheet Number 2/A1:B3", dense=6)
        self.assertEqual(
            [cell["path"].rsplit("/", 1)[1] for cell in dense["children"]],
            ["A1", "B1", "A2", "B2", "A3", "B3"],
        )
        self.assertEqual(dense["children"][1]["format"].get("empty"), True)

    def test_max_nodes_bounds_the_view(self) -> None:
        file = open_fixture(DRAWING)
        error = raised(lambda: file.get("/body", max_nodes=5))
        self.assertError(error, L.LitchiError, C.OutputTooLarge)
        self.assertIn("max_nodes", error.suggestion or "")
        self.assertEqual(file.get("/body/p[1]", 0, max_nodes=1)["path"], "/body/p[1]")
        self.assertError(raised(lambda: file.get("/body/p[1]", 0, max_nodes=0)), L.LitchiError, C.OutputTooLarge)

    def test_negative_arguments(self) -> None:
        file = open_fixture(HYPERLINK)
        for call in (
            lambda: file.get("/body", -1),
            lambda: file.get("/body", max_nodes=-1),
            lambda: file.find("/body", dense=-1),
        ):
            error = raised(call)
            self.assertError(error, L.PropertyError, C.InvalidArgument)
            self.assertIn("must not be negative", error.message)


# ---------------------------------------------------------------------------
# Query
# ---------------------------------------------------------------------------


class QueryTests(ErrorAssertions):
    def test_matches_in_document_order(self) -> None:
        self.assertEqual(
            [view["path"] for view in open_fixture(HYPERLINK).query("run")],
            ["/body/p[1]/r[1]", "/body/p[2]/r[1]"],
        )
        cells = open_fixture(SIMPLE).query("cell")
        self.assertEqual(len(cells), 19)
        self.assertEqual(
            [view["path"] for view in cells[:3]], ["/sheet[1]/A1", "/sheet[1]/C1", "/sheet[1]/A2"]
        )
        self.assertEqual(cells[-1]["path"], "/sheet[2]/C7")

    def test_limit(self) -> None:
        for relative, selector in ((DRAWING, "paragraph"), (SIMPLE, "cell")):
            file = open_fixture(relative)
            every = file.query(selector, max_nodes=10_000)
            self.assertEqual(file.query(selector, None, max_nodes=10_000), every)
            for limit in (0, 1, 2, 5, len(every), len(every) + 10):
                with self.subTest(selector=selector, limit=limit):
                    self.assertEqual(file.query(selector, limit), every[:limit])
                    self.assertEqual(file.query(selector, limit=limit), every[:limit])

    def test_depth_defaults_to_zero(self) -> None:
        file = open_fixture(SIMPLE)
        rows = file.query("row")
        self.assertTrue(rows)
        self.assertTrue(all(row["children"] == [] for row in rows))
        deep = file.query("row", depth=1)
        self.assertEqual([row["path"] for row in deep], [row["path"] for row in rows])
        self.assertEqual(
            [cell["path"] for cell in deep[0]["children"]], ["/sheet[1]/A1", "/sheet[1]/C1"]
        )

    def test_matches_equal_their_get_views(self) -> None:
        for relative, selector in ((DRAWING, "paragraph"), (DRAWING, "table"), (SIMPLE, "cell"), (TABLES, "listobject")):
            file = open_fixture(relative)
            matches = file.query(selector, max_nodes=10_000)
            self.assertTrue(matches, selector)
            for view in matches:
                with self.subTest(selector=selector, path=view["path"]):
                    self.assertEqual(file.get(view["path"], 0), view)

    def test_excel_table_query_includes_a_query_only_range(self) -> None:
        file = open_fixture(TABLES)
        declared, block = file.query("table")
        self.assertEqual([declared], file.query("listobject"))
        self.assertEqual([block], file.query("detectedtable"))
        self.assertEqual(block["type"], "detectedtable")
        self.assertEqual(block["path"], "/sheet[1]/A1:C4")
        self.assertEqual(block["format"]["columns"], "Name,Age,AgeGroup")
        self.assertIs(block["format"]["stable"], False)
        self.assertEqual(file.get(block["path"], 0)["type"], "range")

    def test_predicates(self) -> None:
        file = open_fixture(SIMPLE)
        self.assertEqual(
            [view["path"] for view in file.query("cell[formula]")],
            ["/sheet[2]/A7", "/sheet[2]/C7"],
        )
        numbers = file.query("cell[type=Number]")
        self.assertEqual(len(numbers), 15)
        self.assertTrue(all(view["format"]["type"] == "Number" for view in numbers))
        self.assertEqual(
            [view["path"] for view in file.query("Sheet1!A")], ["/sheet[1]/A1", "/sheet[1]/A2"]
        )
        styled = open_fixture(HYPERLINK).query("paragraph[style=Normal]")
        self.assertEqual([view["path"] for view in styled], ["/body/p[1]", "/body/p[2]"])

    def test_unknown_key_warns_and_matches_nothing(self) -> None:
        file = open_fixture(HYPERLINK)
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            self.assertEqual(file.query("paragraph[styl=Normal]"), [])
        self.assertEqual([warning.category for warning in caught], [UserWarning])
        message = str(caught[0].message)
        self.assertIn("unknown_key: unknown key", message)
        self.assertIn("did you mean 'style'?", message)
        # The warning points at the caller's line.
        self.assertEqual(caught[0].filename, __file__)
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            with self.assertRaises(UserWarning):
                file.query("paragraph[styl=Normal]")

    def test_errors(self) -> None:
        file = open_fixture(DRAWING)
        error = raised(lambda: file.query("p["))
        self.assertError(error, L.PathError, C.InvalidSelector)
        self.assertIsInstance(error, LookupError)
        self.assertError(raised(lambda: file.query("paragraph", -1)), L.PropertyError, C.InvalidArgument)
        self.assertError(raised(lambda: file.query("paragraph", depth=-1)), L.PropertyError, C.InvalidArgument)
        # One budget for the whole result: matches and their children.
        self.assertError(
            raised(lambda: file.query("paragraph", max_nodes=5)), L.LitchiError, C.OutputTooLarge
        )
        self.assertEqual(len(file.query("paragraph", 5, max_nodes=5)), 5)
        self.assertError(
            raised(lambda: file.query("paragraph", 5, depth=1, max_nodes=5)),
            L.LitchiError,
            C.OutputTooLarge,
        )


# ---------------------------------------------------------------------------
# Views
# ---------------------------------------------------------------------------


class ViewTests(ErrorAssertions):
    MODES = (ViewMode.Text, ViewMode.Annotated, ViewMode.Outline, ViewMode.Stats)

    def test_docx_text_and_annotated(self) -> None:
        file = open_fixture(HYPERLINK)
        self.assertEqual(
            file.view(ViewMode.Text),
            "[/body/p[1]] Following is a hyperlink.\n[/body/p[2]] EricWhite.com",
        )
        self.assertEqual(
            file.view(ViewMode.Text, json=True),
            {
                "totalElements": 3,
                "elements": [
                    {"path": "/body/p[1]", "type": "paragraph", "text": "Following is a hyperlink."},
                    {"path": "/body/p[2]", "type": "paragraph", "text": "EricWhite.com"},
                ],
            },
        )
        annotated = file.view(ViewMode.Annotated)
        self.assertEqual(
            annotated.splitlines()[0], "[/body/p[1]] 「Following is a hyperlink.」 ← Normal | (default)"
        )
        self.assertEqual(
            file.view(ViewMode.Annotated, json=True), {"view": "annotated", "content": annotated}
        )

    def test_docx_outline_and_stats(self) -> None:
        file = open_fixture(HYPERLINK)
        self.assertEqual(
            file.view(ViewMode.Outline, json=True),
            {"paragraphs": 2, "tables": 0, "images": 0, "equations": 0, "headings": []},
        )
        # A DOCX stats view is the document shape (mypy narrows a union of
        # TypedDicts by key only when they are final, so it is named).
        stats = cast(DocumentStatsView, file.view(ViewMode.Stats, json=True))
        self.assertEqual((stats["paragraphs"], stats["words"]), (2, 5))
        self.assertEqual(stats.get("styleDistribution"), {"Normal": 2})
        drawing = open_fixture(DRAWING)
        self.assertEqual(
            drawing.view(ViewMode.Outline).splitlines()[0], "185 paragraphs | 5 tables | 15 images"
        )

    def test_xlsx_views(self) -> None:
        file = open_fixture(SIMPLE)
        text = file.view(ViewMode.Text)
        self.assertEqual(
            text.splitlines()[:3],
            ["=== Sheet: Sheet1 ===", "[/sheet[1]/row[1]] A1=test\tC1=1", "[/sheet[1]/row[2]] A2=test 2\tC2=2"],
        )
        data = cast(SheetsTextView, file.view(ViewMode.Text, json=True))
        self.assertEqual([sheet["name"] for sheet in data["sheets"]], ["Sheet1", "Sheet Number 2"])
        self.assertEqual(data["sheets"][0]["rows"][0], {"row": 1, "cells": {"A1": "test", "C1": "1"}})
        self.assertEqual(
            file.view(ViewMode.Outline),
            '├── "Sheet1" (6 rows × 3 cols)\n├── "Sheet Number 2" (5 rows × 6 cols, 2 formula(s))',
        )
        outline = cast(SheetsOutlineView, file.view(ViewMode.Outline, json=True))
        self.assertEqual(
            outline["sheets"][1],
            {"name": "Sheet Number 2", "rows": 5, "cols": 6, "formulas": 2, "errorCells": 0, "tables": 0},
        )
        self.assertEqual(
            file.view(ViewMode.Stats, json=True),
            {
                "sheets": 2,
                "totalCells": 19,
                "emptyCells": 0,
                "formulaCells": 2,
                "errorCells": 0,
                "dataTypeDistribution": {"Number": 15, "SharedString": 4},
            },
        )
        self.assertTrue(file.view(ViewMode.Stats).startswith("Sheets: 2\nTotal Cells: 19\n"))
        annotated = file.view(ViewMode.Annotated)
        self.assertIn("  A7: [10] ← =SUM(A3:D3)", annotated.splitlines())
        self.assertEqual(
            file.view(ViewMode.Annotated, json=True), {"view": "annotated", "content": annotated}
        )

    def test_every_mode_in_both_forms(self) -> None:
        for relative in (HYPERLINK, DRAWING, SIMPLE, TABLES):
            file = open_fixture(relative)
            for mode in self.MODES:
                with self.subTest(fixture=relative, mode=mode):
                    text = file.view(mode)
                    self.assertIsInstance(text, str)
                    self.assertTrue(text)
                    data = file.view(mode, json=True)
                    self.assertIsInstance(data, dict)
                    self.assertTrue(data)
                    # The JSON form is plain JSON data.
                    self.assertEqual(json.loads(json.dumps(data)), data)

    def test_mode_names_parse_with_aliases_and_case(self) -> None:
        file = open_fixture(SIMPLE)
        for alias, mode in (
            ("t", ViewMode.Text),
            ("A", ViewMode.Annotated),
            ("o", ViewMode.Outline),
            ("STATS", ViewMode.Stats),
            ("text", ViewMode.Text),
        ):
            with self.subTest(alias=alias):
                self.assertIs(ViewMode.parse(alias), mode)
                self.assertEqual(file.view(ViewMode.parse(alias)), file.view(mode))

    def test_view_options_are_not_offered_yet(self) -> None:
        # litchi-ops keeps its view options (OfficeCLI's --start, --end,
        # --max-lines, --cols, --range) internal.
        file = open_fixture(DRAWING)
        view = cast(Callable[..., object], file.view)
        for keyword in ("start", "end", "max_lines", "columns", "range"):
            with self.subTest(keyword=keyword):
                with self.assertRaises(TypeError):
                    view(ViewMode.Text, **{keyword: 1})

    def test_argument_errors(self) -> None:
        docx = open_fixture(HYPERLINK)
        # A mode name is not a mode: text is converted explicitly.
        error = raised(lambda: docx.view(cast(ViewMode, "outline")))
        self.assertError(error, L.PropertyError, C.InvalidArgument)
        self.assertIn("ViewMode.parse", error.suggestion or "")
        for name in ("outlien", "nonsense"):
            with self.subTest(name=name):
                error = raised(lambda: ViewMode.parse(name))
                self.assertError(error, L.PropertyError, C.InvalidArgument)
                self.assertIn("Text, Annotated, Outline, Stats", error.suggestion or "")

    def test_modes_outside_the_semantic_views_are_unsupported(self) -> None:
        file = open_fixture(HYPERLINK)
        for mode in (
            ViewMode.Html,
            ViewMode.Svg,
            ViewMode.Screenshot,
            ViewMode.Pdf,
        ):
            for as_json in (False, True):
                with self.subTest(mode=mode, json=as_json):
                    error = raised(lambda: file.view(mode, json=as_json))
                    self.assertError(error, L.UnsupportedError, C.UnsupportedCapability)

    def test_forms_view_of_a_document_without_forms_is_empty(self) -> None:
        file = open_fixture(HYPERLINK)
        self.assertEqual(file.view(ViewMode.Forms), "")
        self.assertEqual(file.view(ViewMode.Forms, json=True), {"forms": []})

    def test_issues_view_matches_validation(self) -> None:
        file = open_fixture(HYPERLINK)
        self.assertTrue(file.view(ViewMode.Issues).startswith("Validation: "))
        self.assertEqual(file.view(ViewMode.Issues, json=True), file.validate())


# ---------------------------------------------------------------------------
# Capabilities
# ---------------------------------------------------------------------------


class SchemaTests(unittest.TestCase):
    """``litchi_py.schema(format)`` is the Rust registry export
    (``crates/litchi-ops/tests/golden/registry/<format>.json``)."""

    def test_schema_equals_the_rust_registry_golden(self) -> None:
        for name in ("doc", "docx", "ppt", "pptx", "rtf", "xls", "xlsb", "xlsx"):
            with self.subTest(format=name):
                exported = L.schema(FileFormat.parse(name))
                expected = golden(f"registry/{name}.json")
                self.assertEqual(exported, expected)
                self.assertEqual(json.dumps(exported), json.dumps(expected))
        self.assertEqual(L.schema(FileFormat.Docx), L.schema(FileFormat.parse(".DOCX")))

    def test_typed_dict_matches_the_export(self) -> None:
        keys = [key for key in typing.get_type_hints(Schema) if key != "pending"]
        self.assertEqual(list(L.schema(FileFormat.Docx)), keys)
        # Only DOCX has an item that dumps alone write.
        keys.remove("batchReplay")
        self.assertEqual(list(L.schema(FileFormat.Xlsx)), keys)
        # Every claimed format has a registry, so no
        # format exports the `pending` shape in this build.
        self.assertEqual(L.schema(FileFormat.Pages), golden("registry/pages.json"))
        self.assertTrue(L.schema(FileFormat.Numbers)["elements"])

    def test_unknown_format_names_raise(self) -> None:
        error = raised(lambda: FileFormat.parse("txt"))
        self.assertIsInstance(error, L.PropertyError)
        self.assertIs(error.code, C.InvalidArgument)
        # A name is not a format: schema takes FileFormat members only.
        with self.assertRaises(L.PropertyError):
            L.schema(cast(FileFormat, "docx"))


class CapabilitiesTests(unittest.TestCase):
    def test_reports_equal_the_rust_goldens(self) -> None:
        for relative, name in ((DRAWING, "docx"), (TABLES, "xlsx"), (PPTX, "pptx")):
            with self.subTest(format=name):
                report = open_fixture(relative).capabilities()
                # Only a file's report says whether its handle retained the
                # editor's source; Capabilities::of (the golden) does not.
                self.assertIs(type(report.pop("retainsSource")), bool)
                expected = golden(f"capabilities/{name}.json")
                self.assertEqual(report, expected)
                self.assertEqual(json.dumps(report), json.dumps(expected))

    def test_typed_dicts_match_the_report(self) -> None:
        report = open_fixture(DRAWING).capabilities()
        self.assertEqual(list(report), list(typing.get_type_hints(Capabilities)))
        support_keys = set(typing.get_type_hints(Support))
        for support in (*report["verbs"].values(), *report["views"].values()):
            self.assertTrue(set(support) <= support_keys, support)
        self.assertEqual(violations(report, Capabilities), [])

    def test_verbs_views_and_elements(self) -> None:
        report = open_fixture(SIMPLE).capabilities()
        self.assertEqual((report["format"], report["state"]), ("xlsx", "open"))
        for verb in ("get", "find", "query", "view", "set", "add", "edit", "batch", "save"):
            self.assertEqual(report["verbs"][verb], {"supported": True})
        for mode in ("text", "annotated", "outline", "stats"):
            self.assertTrue(report["views"][mode]["supported"])
        self.assertFalse(report["views"]["pdf"]["supported"])
        cell = next(element for element in report["elements"] if element["element"] == "cell")
        self.assertIn("font.bold", cell["properties"])
        paragraph = next(
            element
            for element in open_fixture(HYPERLINK).capabilities()["elements"]
            if element["element"] == "paragraph"
        )
        self.assertIn("style", paragraph["properties"])

    def test_reads_agree_with_the_report_for_every_format(self) -> None:
        for relative, _ in FORMATS:
            with self.subTest(fixture=relative):
                file = open_fixture(relative)
                verb = file.capabilities()["verbs"]["get"]
                if verb["supported"]:
                    self.assertEqual(file.get("/", 0)["path"], "/")
                else:
                    error = raised(lambda: file.get("/"))
                    self.assertEqual(error.code.value, verb.get("code"))
                    self.assertIn(verb.get("followUp", ""), error.suggestion or "")


class PptxReadTests(unittest.TestCase):
    """PPTX reads through the unified reader."""

    def test_reads_answer_slide_paths(self) -> None:
        file = open_fixture(PPTX)
        root = file.get("/")
        self.assertEqual(root["type"], "presentation")
        slides = [child["path"] for child in root["children"] if child["type"] == "slide"]
        self.assertEqual(slides, ["/slide[1]", "/slide[2]"])
        self.assertEqual(file.find("/slide[1]"), file.get("/slide[1]"))
        self.assertIsNone(file.find("/slide[9]"))
        for view in file.query("shape"):
            with self.subTest(path=view["path"]):
                self.assertEqual(file.get(view["path"], 0), view)
        self.assertTrue(file.view(ViewMode.Text))
        self.assertIsInstance(file.view(ViewMode.Outline, json=True), dict)

    def test_the_file_reports(self) -> None:
        file = open_fixture(PPTX)
        self.assertIs(file.format, FileFormat.Pptx)
        report = file.capabilities()
        self.assertEqual(report["state"], "open")
        self.assertEqual(report["verbs"]["get"], {"supported": True})
        self.assertEqual(file.text(), L.Presentation.open(fixture(PPTX)).text())
        metadata = file.metadata()
        assert metadata is not None
        self.assertEqual(metadata.get("created"), "2007-08-15T06:51:09Z")


# ---------------------------------------------------------------------------
# Signed and locked files
# ---------------------------------------------------------------------------


class SignedAndLockedTests(ErrorAssertions):
    def test_signed_files_read_through(self) -> None:
        docx = open_fixture(SIGNED_DOCX)
        self.assertEqual(repr(docx), "<File: Docx, signed>")
        self.assertEqual(docx.capabilities()["state"], "signed")
        self.assertEqual(docx.get("/body/p[1]").get("text"), "Hello world")
        self.assertEqual(
            [view["path"] for view in docx.query("paragraph")], ["/body/p[1]", "/body/p[2]"]
        )
        self.assertEqual(docx.view(ViewMode.Text), "[/body/p[1]] Hello world\n[/body/p[2]]")
        self.assertEqual(docx.text(), L.Document.open(fixture(SIGNED_DOCX)).text())
        xlsx = open_fixture(SIGNED_XLSX)
        self.assertEqual(xlsx.capabilities()["state"], "signed")
        self.assertEqual(xlsx.get("/")["children"][0]["path"], "/sheet[1]")
        self.assertTrue(xlsx.view(ViewMode.Text).startswith("=== Sheet: Sheet1 ==="))

    def test_locked_files_open_and_refuse_every_read(self) -> None:
        for relative, format in LOCKED:
            with self.subTest(fixture=relative):
                file = open_fixture(relative)
                self.assertIs(file.format, format)
                self.assertEqual(repr(file), f"<File: {format.name}, locked>")
                report = file.capabilities()
                self.assertEqual(report["state"], "locked")
                for verb in ("get", "find", "query", "view"):
                    self.assertEqual(report["verbs"][verb].get("code"), "document_protected")
                calls: tuple[Callable[[], object], ...] = (
                    lambda: file.get("/"),
                    lambda: file.find("/"),
                    lambda: file.query("paragraph"),
                    lambda: file.view(ViewMode.Text),
                    lambda: file.view(ViewMode.Stats, json=True),
                    file.text,
                    file.metadata,
                )
                for call in calls:
                    error = raised(call)
                    self.assertError(
                        error, L.ProtectedError, C.DocumentProtected, PROTECTED_SUGGESTION
                    )
                    self.assertEqual(error.message, f"the {format.name} document is encrypted")


# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------


class ErrorTests(ErrorAssertions):
    def test_path_errors_keep_code_message_and_suggestion(self) -> None:
        file = open_fixture(DRAWING)
        error = raised(lambda: file.get("/body/paragrph[1]"))
        self.assertError(error, L.PathError, C.InvalidPath, 'did you mean "paragraph"?')
        # Messages are content-free: no path text in them.
        self.assertEqual(error.message, "unknown element at byte 6")
        self.assertIsInstance(error, LookupError)
        error = raised(lambda: file.get("/body/p[9999]"))
        self.assertError(
            error,
            L.PathError,
            C.PathNotFound,
            "available at the parent element: p[1]..p[185], tbl[1]..tbl[5], section[1]",
        )
        self.assertEqual(error.message, "requested p was not found at byte 6")
        self.assertEqual(
            str(error), f"{error.message} (suggestion: {error.suggestion})"
        )
        self.assertIsNone(error.item)
        error = raised(lambda: file.get("/slide[1]"))
        self.assertError(error, L.PathError, C.UnsupportedPath)
        self.assertIn("Docx paths start at /body", error.suggestion or "")
        error = raised(lambda: file.get("/body/p["))
        self.assertError(error, L.PathError, C.InvalidPath, None)
        self.assertIn("at byte 8", error.message)
        error = raised(lambda: open_fixture(SIMPLE).get("/NoSheet/A1"))
        self.assertError(
            error, L.PathError, C.PathNotFound, "available at the parent element: sheet[1]..sheet[2]"
        )
        error = raised(lambda: open_fixture(SIMPLE).get("/body"))
        self.assertError(error, L.PathError, C.UnsupportedPath)

    def test_reads_after_the_source_changed(self) -> None:
        for relative, path in ((HYPERLINK, "/body/p[1]"), (SIMPLE, "/Sheet1/A1")):
            with self.subTest(fixture=relative), tempfile.TemporaryDirectory() as directory:
                copy = copy_fixture(relative, directory)
                file = L.open(copy)
                modify_in_place(copy)
                calls: tuple[Callable[[], object], ...] = (
                    lambda: file.get(path),
                    file.text,
                    lambda: file.view(ViewMode.Text),
                )
                for call in calls:
                    error = raised(call)
                    self.assertError(error, L.IoError, C.IoError)
                    self.assertIn("source changed", error.message)


# ---------------------------------------------------------------------------
# Lifecycle
# ---------------------------------------------------------------------------


class LifecycleTests(ErrorAssertions):
    def test_context_manager_closes(self) -> None:
        with open_fixture(HYPERLINK) as file:
            self.assertIsInstance(file, L.File)
            self.assertFalse(file.closed)
            self.assertEqual(file.get("/body/p[2]").get("text"), "EricWhite.com")
        self.assertTrue(file.closed)
        self.assertEqual(repr(file), "<File: Docx, closed>")

    def test_exceptions_propagate_and_the_file_closes(self) -> None:
        file = open_fixture(HYPERLINK)
        with self.assertRaises(KeyError):
            with file:
                raise KeyError("inside")
        self.assertTrue(file.closed)
        # It never suppresses: the runtime returns None, as the stub says.
        exit_: Callable[[None, None, None], object] = getattr(file, "__exit__")
        self.assertIsNone(exit_(None, None, None))

    def test_reads_after_close(self) -> None:
        file = open_fixture(SIMPLE)
        file.close()
        file.close()  # idempotent
        self.assertTrue(file.closed)
        self.assertIs(file.format, FileFormat.Xlsx)  # still known
        calls: tuple[Callable[[], object], ...] = (
            lambda: file.get("/"),
            lambda: file.find("/"),
            lambda: file.query("cell"),
            lambda: file.view(ViewMode.Text),
            file.capabilities,
            file.text,
            file.metadata,
            file.__enter__,
        )
        for call in calls:
            error = raised(call)
            self.assertError(error, L.IoError, C.FileRequired, "open it again with litchi_py.open")
            self.assertEqual(error.message, "the file is closed")
            self.assertIsInstance(error, OSError)

    def test_views_outlive_the_file(self) -> None:
        file = open_fixture(HYPERLINK)
        view = file.get("/body", 2)
        file.close()
        del file
        self.assertEqual(view["children"][0].get("text"), "Following is a hyperlink.")

    def test_results_are_independent_copies(self) -> None:
        file = open_fixture(HYPERLINK)
        first = file.get("/body")
        first["children"].clear()
        first["format"]["changed"] = True
        self.assertEqual(len(file.get("/body")["children"]), 3)
        self.assertEqual(file.get("/body")["format"], {})


# ---------------------------------------------------------------------------
# Text and metadata
# ---------------------------------------------------------------------------


class TextAndMetadataTests(unittest.TestCase):
    def test_text_is_the_family_readers_text(self) -> None:
        families: tuple[tuple[str, Callable[[str], L.Document | L.Workbook | L.Presentation]], ...] = (
            (HYPERLINK, L.Document.open),
            (DRAWING, L.Document.open),
            (SIMPLE, L.Workbook.open),
            (PPTX, L.Presentation.open),
        )
        for relative, opener in families:
            with self.subTest(fixture=relative):
                self.assertEqual(open_fixture(relative).text(), opener(fixture(relative)).text())

    def test_metadata(self) -> None:
        self.assertEqual(
            open_fixture(SIMPLE).metadata(),
            {
                "author": "Nick Burch",
                "last_modified_by": "Nick Burch",
                "created": "2015-03-13T11:12:37Z",
                "modified": "2015-03-13T11:16:26Z",
                # docProps/app.xml joins the core properties.
                "application": "Microsoft Excel",
                "security": 0,
            },
        )
        docx = open_fixture(HYPERLINK).metadata()
        assert docx is not None
        self.assertEqual((docx.get("author"), docx.get("revision")), ("Eric White", "2"))
        for relative, _ in FORMATS:
            metadata = open_fixture(relative).metadata()
            with self.subTest(fixture=relative):
                if metadata is not None:
                    self.assertEqual(violations(metadata, Metadata), [])


if __name__ == "__main__":
    unittest.main()
