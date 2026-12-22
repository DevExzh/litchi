"""The unified write API: ``litchi_py.create``, the ``File`` write verbs
(``set``, ``add``, ``remove``, ``move``, ``swap``), transactions (``edit``,
``Edit``), OfficeCLI batches (``batch``, ``apply``) and publication
(``save``, ``save_as``, ``to_bytes``, ``unsign``).

Oracles, strongest first:

* **Rust equivalence.** Two routes into the same Rust verb must publish the
  same bytes: a dict and the same props as OfficeCLI's ``"key=value"`` list in batch JSON, dict items and
  the same items as JSON text, one batch and the same sets one by one.
* **Read-back.** What a write did is read back through the unified read
  API (node views, ``text()``), from the returned File and after
  ``to_bytes``/``open_bytes`` or ``save_as``/``open``.
* **Immutability.** The File a verb is called on publishes the same bytes
  before and after the verb.
* **The capability report.** Every write verb a format's report marks
  unsupported raises ``UnsupportedError`` with the report's code.

Formats: every verb is exercised on every format whose capability report
supports it (DOCX, XLSX, PPTX, XLSB, DOC, XLS, PPT, RTF, ODS, ODT, ODP); no
format refuses every write verb. The cross-thread and GIL tests of the write verbs
are in test_threads.py.
"""

from __future__ import annotations

import functools
import io
import json
import os
import pickle
import tempfile
import unittest
import zipfile
from typing import Callable, Dict, Iterator, List, Optional, Sequence, Tuple, Type, TypeVar, cast

from _support import L, fixture
from litchi_py import (
    BatchMode,
    Commit,
    Edit,
    ElementKind,
    ErrorCode,
    File,
    FileFormat,
    ItemResult,
    LitchiError,
    Patch,
    Path,
)
from litchi_py.types import BatchItem, BatchPropValue, Metadata, Props, SetItem, VerbName
from litchi_py.vocabulary import PropertyKey

F = FileFormat
K = ElementKind
T = TypeVar("T")
E = ErrorCode

SIGNED_DOCX = "poi/test-data/xmldsign/hello-world-signed.docx"
SIGNED_XLSX = "poi/test-data/xmldsign/hello-world-signed.xlsx"
LOCKED = ("ole/doc/PasswordProtected.doc", "ole/xls/password.xls")
#: A PPT whose third shape holds plain text.
EDITABLE_PPT = "ole/ppt/text_shapes.ppt"
SLIDESHOW_PPT = "ole/ppt/SampleShow.ppt"
#: A PPT whose shapes hold only date fields, which a text set must keep.
FIELD_PPT = "poi/test-data/slideshow/datetime.ppt"
NOTES_PPT = "poi/test-data/slideshow/basic_test_ppt_file.ppt"
#: An RTF body of one contiguous root-level span, which the RTF structural
#: edits (remove, move, swap) require.
RTF_INPUT = rb"{\rtf1\ansi First\par Second\par Third\par Fourth}"

#: The formats ``create`` builds.
CREATABLE: Tuple[FileFormat, ...] = (
    F.Docx, F.Xlsx, F.Pptx, F.Xlsb, F.Doc, F.Xls, F.Ppt, F.Rtf, F.Ods, F.Odt, F.Odp,
    # The remaining ODF formats.
    F.Oth, F.Odm, F.Odg, F.Odc, F.Odi, F.Odb, F.Odf,
    # Numbers builds a blank workbook.
    F.Numbers,
    # Pages builds its minimal document, Keynote its minimal
    # presentation.
    F.Pages, F.Keynote,
)
#: The formats File holds read-only, and a fixture of each: none since ODT,
#: ODS and ODP gained writers.
READ_ONLY: Tuple[Tuple[str, str], ...] = ()
#: An ODP fixture for the presentation write verbs.
ODP_INPUT = "odf/odp/tdf169979.odp"
#: Python suggestion of a document_protected error on a locked file.
PROTECTED_SUGGESTION = (
    "remove the password in the application that created the file; "
    "litchi_py cannot unlock encrypted documents yet"
)
SIGNED_SUGGESTION = (
    "remove the signature explicitly with File.unsign() before editing; "
    "the first write then publishes the document without it"
)
#: Text boxes are added as ``ElementKind.Textbox`` through ``add_dynamic``:
#: the registry marks textbox as not addable (its ``operations.add`` flag is
#: false in every format), so the generated ``add`` overloads have none for
#: it, yet the runtime adds one. The registry flag is the cause.
TEXTBOX = K.Textbox


def raised(call: Callable[[], object]) -> LitchiError:
    """The LitchiError ``call`` raises; fails the test when it returns."""
    try:
        result = call()
    except LitchiError as error:
        return error
    raise AssertionError(f"expected a LitchiError, got {result!r}")


def texts(file: File, path: str | Path) -> List[Optional[str]]:
    """The texts of the children of ``path``."""
    return [child.get("text") for child in file.get(path)["children"]]


def child_paths(file: File, path: str | Path, kind: Optional[str] = None) -> List[str]:
    return [
        child["path"]
        for child in file.get(path)["children"]
        if kind is None or child["type"] == kind
    ]


def docx_with(*paragraphs: str) -> File:
    file = L.create(F.Docx)
    for text in paragraphs:
        file, _ = file.add("/body", K.Paragraph, {"text": text})
    return file


def cell_text(file: File, path: str | Path) -> Optional[str]:
    return file.get(path, 0).get("text")


def metadata(file: File) -> Metadata:
    found = file.metadata()
    assert found is not None
    return found


def sheet_names(file: File) -> List[Optional[str]]:
    return [child.get("preview") for child in file.get("/")["children"] if child["type"] == "sheet"]


def slide_previews(file: File) -> List[Optional[str]]:
    return [file.get(path, 0).get("preview") for path in child_paths(file, "/", "slide")]


def results(commit: Commit[None]) -> List[ItemResult]:
    found = commit.results
    assert found is not None
    return found


def the_patch(commit: Commit[T]) -> Patch:
    patch = commit.patch
    assert patch is not None
    return patch


def outcome(result: ItemResult) -> Tuple[int, bool, Optional[bool], Optional[str], Optional[int]]:
    """A successful item's members: index, success, changed, path, matched."""
    path = None if result.path is None else str(result.path)
    return (result.index, result.success, result.changed, path, result.matched)


class WriteAssertions(unittest.TestCase):
    def assertError(
        self,
        error: LitchiError,
        cls: Type[LitchiError],
        code: ErrorCode,
        suggestion: Optional[str] = None,
        *,
        check_suggestion: bool = False,
    ) -> None:
        self.assertIs(type(error), cls, repr(error))
        self.assertIs(error.code, code)
        if suggestion is not None or check_suggestion:
            self.assertEqual(error.suggestion, suggestion)

    def assertUnchanged(self, file: File, before: bytes) -> None:
        """``file`` still publishes ``before``."""
        self.assertEqual(file.to_bytes(), before)

    def assertReopens(self, file: File) -> File:
        """``file``'s bytes reopen as the same format with the same text."""
        reopened = L.open_bytes(file.to_bytes())
        self.assertIs(reopened.format, file.format)
        self.assertEqual(reopened.text(), file.text())
        return reopened


# ---------------------------------------------------------------------------
# create
# ---------------------------------------------------------------------------


class CreateTests(WriteAssertions):
    def test_every_creatable_format(self) -> None:
        for name in CREATABLE:
            with self.subTest(format=name):
                file = L.create(name)
                self.assertIs(file.format, name)
                self.assertFalse(file.signed or file.locked or file.closed)
                self.assertEqual(file.get("/", 0)["path"], "/")
                self.assertReopens(file)
                self.assertEqual(file.capabilities()["verbs"]["create"], {"supported": True})

    def test_format_values_and_names(self) -> None:
        self.assertIs(L.create(F.Docx).format, F.Docx)
        for value in ("docx", "DOCX", ".docx", "Docx"):
            with self.subTest(value=value):
                self.assertIs(L.create(F.parse(value)).format, F.Docx)
        self.assertIs(L.create(format=F.Xlsx).format, F.Xlsx)
        self.assertIs(F("xlsx"), F.Xlsx)

    def test_bad_format_arguments(self) -> None:
        error = raised(lambda: F.parse("docz"))
        self.assertError(error, L.PropertyError, E.InvalidArgument)
        self.assertIn("docx", (error.suggestion or "").lower())
        # A str or any other non-member is refused: text goes through parse.
        for value in ("docx", 5):
            with self.subTest(value=value):
                error = raised(lambda: L.create(cast(FileFormat, value)))
                self.assertError(error, L.PropertyError, E.InvalidArgument)

    def test_iwork_replace(self) -> None:
        for path, term in [
            ("pages/body-sections-unicode.pages", "Pages"),
            ("keynote/basic.key", "Keynote"),
            ("numbers/basic.numbers", "Numbers"),
        ]:
            file = L.open(fixture("iwork/" + path))
            changed = file.replace("/", term.lower(), "REVISED", match_case=False, whole_word=True)
            self.assertIn("REVISED", L.open_bytes(changed.to_bytes()).text())
            self.assertIn(term, file.text())

    def test_iwork_writes_round_trip(self) -> None:
        # The iWork leaves' focused writes through litchi_py.
        pages = L.open(fixture("iwork/pages/body-sections-unicode.pages"))
        edited = pages.set("/body/p[2]", {"text": "From Python"})
        self.assertEqual(L.open_bytes(edited.to_bytes()).get("/body/p[2]", 0).get("text"), "From Python")
        numbers = L.open(fixture("iwork/numbers/basic.numbers"))
        edited = numbers.set("/sheet[1]/table[1]/B3", {"value": 12})
        cell = L.open_bytes(edited.to_bytes()).get("/sheet[1]/table[1]/B3", 0)
        self.assertEqual(cell["format"]["value"], 12)
        keynote = L.open(fixture("iwork/keynote/basic.key"))
        edited = keynote.set("/slide[1]", {"hidden": True})
        self.assertTrue(L.open_bytes(edited.to_bytes()).get("/slide[1]", 0)["format"]["hidden"])

    def test_keynote_structural_writes_round_trip(self) -> None:
        # Keynote slides, paragraphs and drawables.
        deck = L.open(fixture("iwork/keynote/multi-slide.key"))
        copied, path = deck.add("/", K.Slide, {"from": "/slide[2]"}, index=0)
        self.assertEqual(str(path), "/slide[1]")
        reopened = L.open_bytes(copied.to_bytes())
        self.assertEqual(reopened.get("/slide[1]/placeholder[title]", 0).get("text"), "Agenda")
        removed = L.open_bytes(copied.remove("/slide[1]").to_bytes())
        self.assertEqual(removed.get("/slide[1]/placeholder[title]", 0).get("text"), "Litchi multi-slide fixture")
        self.assertEqual(len(removed.query("slide")), len(deck.query("slide")))
        swapped = deck.swap("/slide[1]", "/slide[2]")
        self.assertEqual(swapped.get("/slide[1]/placeholder[title]", 0).get("text"), "Agenda")
        moved = swapped.move("/slide[1]", index=1)
        self.assertEqual(moved.get("/slide[2]/placeholder[title]", 0).get("text"), "Agenda")
        boxed, box = deck.add_dynamic("/slide[1]", TEXTBOX, {"text": "From Python", "x": "1in"})
        self.assertEqual(str(box), "/slide[1]/shape[2]")
        self.assertEqual(L.open_bytes(boxed.to_bytes()).get(box, 0).get("text"), "From Python")
        body = "/slide[2]/placeholder[body]"
        added, paragraph = deck.add(body, K.Paragraph, {"text": "Fourth topic"})
        self.assertEqual(str(paragraph), "/slide[2]/placeholder[2]/paragraph[4]")
        edited = added.set(str(body) + "/p[1]", {"text": "Changed"})
        self.assertEqual(edited.get(str(body) + "/p[1]", 0).get("text"), "Changed")
        # Removing a title placeholder hides it (`hidden` is
        # set-only); setting `hidden` to false shows it again.
        hidden = deck.remove("/slide[1]/placeholder[title]")
        self.assertNotEqual(hidden.to_bytes(), deck.to_bytes())
        shown = L.open_bytes(hidden.to_bytes()).set("/slide[1]/placeholder[title]", {"hidden": False})
        self.assertEqual(shown.get("/slide[1]/placeholder[title]", 0).get("text"), "Litchi multi-slide fixture")
        created = L.create(F.Keynote)
        grown, _ = created.add("/", K.Slide)
        self.assertEqual(len(grown.query("slide")), len(created.query("slide")) + 1)

    def test_numbers_sheets_and_tables_are_added_and_removed(self) -> None:
        # Numbers sheet and table lifecycle through litchi_py.
        workbook = L.create(F.Numbers)
        added, path = workbook.add("/", K.Sheet, {"name": "Extra"}, index=0)
        self.assertEqual(str(path), "/sheet[1]")
        with_table, table = added.add("/sheet[1]", K.Table, {"name": "Data", "rowCount": 3, "columnCount": 2})
        self.assertEqual(str(table), "/sheet[1]/table[1]")
        reopened = L.open_bytes(with_table.to_bytes())
        self.assertEqual(reopened.get(table, 0)["format"]["rowCount"], 3)
        written = reopened.set("/sheet[1]/table[1]/B2", {"value": 5})
        self.assertEqual(L.open_bytes(written.to_bytes()).get("/sheet[1]/table[1]/B2", 0)["format"]["value"], 5)
        removed = with_table.remove("/sheet[1]")
        self.assertEqual(L.open_bytes(removed.to_bytes()).get("/", 0)["format"]["sheetCount"], 1)

    def test_iwork_element_writes_round_trip(self) -> None:
        # Numbers rows and columns, character properties and
        # table cells across the iWork formats.
        workbook = L.create(F.Numbers).set("/sheet[1]/table[1]/B2", {"value": 5})
        rows = workbook.get("/sheet[1]/table[1]", 0)["format"]["rowCount"]
        assert isinstance(rows, int)
        grown, row = workbook.add("/sheet[1]/table[1]", K.Row, {}, index=1)
        self.assertEqual(str(row), "/sheet[1]/table[1]/row[2]")
        reopened = L.open_bytes(grown.to_bytes())
        self.assertEqual(reopened.get("/sheet[1]/table[1]", 0)["format"]["rowCount"], rows + 1)
        self.assertEqual(reopened.get("/sheet[1]/table[1]/B3", 0)["format"]["value"], 5)
        shrunk = L.open_bytes(reopened.remove(row).to_bytes())
        self.assertEqual(shrunk.get("/sheet[1]/table[1]/B2", 0)["format"]["value"], 5)
        widened, column = workbook.add("/sheet[1]/table[1]", K.Col, {}, index=0)
        self.assertEqual(str(column), "/sheet[1]/table[1]/col[1]")
        self.assertEqual(L.open_bytes(widened.to_bytes()).get("/sheet[1]/table[1]/C2", 0)["format"]["value"], 5)
        bold = workbook.set("/sheet[1]/table[1]/B2", {"font.bold": True, "font.size": "18pt"})
        self.assertEqual(L.open_bytes(bold.to_bytes()).get("/sheet[1]/table[1]/B2", 0)["format"]["value"], 5)
        pages = L.open(fixture("iwork/pages/basic.pages"))
        styled = pages.set("/body/p[1]", {"font.italic": True})
        self.assertEqual(L.open_bytes(styled.to_bytes()).get("/body/p[1]", 0).get("text"), pages.get("/body/p[1]", 0).get("text"))
        tables = L.open(fixture("iwork/pages/body-table-catalog-native.pages"))
        written = tables.set("/body/tbl[1]/tr[1]/tc[1]", {"text": "From Python"})
        self.assertEqual(L.open_bytes(written.to_bytes()).get("/body/tbl[1]/tr[1]/tc[1]", 0).get("text"), "From Python")
        deck = L.open(fixture("iwork/keynote/multi-slide.key"))
        boxed, box = deck.add_dynamic("/slide[1]", TEXTBOX, {"text": "Styled"})
        run = str(box) + "/p[1]/run[1]"
        styled = L.open_bytes(boxed.set(run, {"bold": True, "color": "C80000"}).to_bytes())
        self.assertTrue(styled.get(run, 0)["format"]["bold"])
        cells = L.open(fixture("iwork/keynote/table-discovery.key"))
        cell = cells.query("tc")[0]["path"]
        self.assertEqual(L.open_bytes(cells.set(cell, {"text": "Cell"}).to_bytes()).get(cell, 0).get("text"), "Cell")

    def test_a_created_file_has_no_path(self) -> None:
        error = raised(lambda: L.create(F.Docx).save())
        self.assertError(error, L.IoError, E.FileRequired)
        self.assertIsInstance(error, OSError)


# ---------------------------------------------------------------------------
# Verbs, per format
# ---------------------------------------------------------------------------


class DocxVerbTests(WriteAssertions):
    def test_unrelated_story_relationships_leave_style_and_numbering_edits_alone(self) -> None:
        blank = docx_with("Hello").to_bytes()
        office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        cases: Tuple[Tuple[str, str, PropertyKey], ...] = (
            ("styles", "/styles/Normal", "font.ascii"),
            ("numbering", "/numbering/abstractNum[1]/level[1]", "font"),
        )
        for role in ("header", "footer"):
            for name, path, key in cases:
                for prefix, target in (
                    ("https://example.org/graphics", f"./{name}.xml"),
                    (office, "../../word/orphan.xml"),
                ):
                    relation = (
                        f'<Relationship Id="rIdUnused" Type="{prefix}/{role}" Target="{target}"/>'
                    )
                    data = io.BytesIO()
                    with zipfile.ZipFile(io.BytesIO(blank)) as src, zipfile.ZipFile(data, "w") as dst:
                        for member in src.namelist():
                            part = src.read(member)
                            if member == "word/_rels/document.xml.rels":
                                part = part.replace(b"</Relationships>", relation.encode() + b"</Relationships>")
                            dst.writestr(member, part)
                    source = L.open_bytes(data.getvalue())
                    report = source.validate()
                    self.assertEqual(report["valid"], prefix != office)
                    commit = source.batch([{"command": "set", "path": path, "props": {key: "Alfa"}}])
                    saved = L.open_bytes(commit.file.to_bytes())
                    self.assertEqual(saved.get(path, 0)["format"][key], "Alfa")
                    self.assertEqual(saved.text(), source.text())
                    self.assertEqual(saved.validate(), report)
                    self.assertEqual(the_patch(commit).inverse().apply(commit.file).to_bytes(), data.getvalue())

    def test_set_typed_values_on_runs_and_paragraphs(self) -> None:
        file = docx_with("Hello")
        before = file.to_bytes()
        changed = file.set("/body/p[1]/r[1]", {"bold": True, "size": 14, "color": "1F4E79"})
        run = changed.get("/body/p[1]/r[1]", 0)["format"]
        self.assertEqual((run["bold"], run["size"], run["color"]), (True, "14pt", "#1F4E79"))
        self.assertEqual(changed.set("/body/p[1]/r[1]", {"size": 10.5}).get("/body/p[1]/r[1]", 0)["format"]["size"], "10.5pt")
        cleared = changed.set("/body/p[1]/r[1]", {"bold": None})
        self.assertNotIn("bold", cleared.get("/body/p[1]/r[1]", 0)["format"])
        aligned = file.set("/body/p[1]", {"align": "center", "text": "Bye"})
        self.assertEqual(aligned.get("/body/p[1]", 0)["format"]["align"], "center")
        self.assertEqual(aligned.get("/body/p[1]", 0).get("text"), "Bye")
        self.assertUnchanged(file, before)
        self.assertEqual(L.open_bytes(changed.to_bytes()).get("/body/p[1]/r[1]", 0), changed.get("/body/p[1]/r[1]", 0))

    def test_set_through_a_scoped_selector(self) -> None:
        file = docx_with("a", "b")
        bold = file.set("/body/p[1]/r", {"bold": True})
        self.assertTrue(bold.get("/body/p[1]/r[1]", 0)["format"]["bold"])
        self.assertNotIn("bold", bold.get("/body/p[2]/r[1]", 0)["format"])
        error = raised(lambda: file.set("run", {"bold": True}))
        self.assertError(error, L.PathError, E.BareSelectorRejected)

    def test_add_paragraphs_and_runs_with_placement(self) -> None:
        file = docx_with("A", "B")
        added, path = file.add("/body", K.Paragraph, {"text": "C"})
        self.assertEqual(str(path), "/body/p[3]")
        self.assertEqual(texts(added, "/body")[:3], ["A", "B", "C"])
        self.assertEqual(str(file.add("/body", K.Paragraph, {"text": "Z"}, index=0)[1]), "/body/p[1]")
        self.assertEqual(texts(file.add("/body", K.Paragraph, {"text": "Z"}, after="/body/p[1]")[0], "/body")[:3], ["A", "Z", "B"])
        self.assertEqual(texts(file.add("/body", K.Paragraph, {"text": "Z"}, before="/body/p[1]")[0], "/body")[:3], ["Z", "A", "B"])
        with_run, run = file.add("/body/p[1]", K.Run, {"text": "!", "bold": True})
        self.assertEqual(str(run), "/body/p[1]/r[2]")
        self.assertEqual(with_run.get(run, 0)["format"]["bold"], True)
        self.assertEqual(str(file.add("/body", K.Paragraph)[1]), "/body/p[3]")
        self.assertEqual(file.add("/body", type=K.Paragraph, props={"text": "kw"})[0].get("/body/p[3]", 0).get("text"), "kw")
        # The parent and placements take a Path as well as path text.
        body = Path.root().child(K.Body)
        placed, at = file.add(body, K.Paragraph, {"text": "P"}, after=Path.parse("/body/p[1]"))
        self.assertEqual((str(at), texts(placed, body)[:3]), ("/body/p[2]", ["A", "P", "B"]))

    def test_remove_move_and_swap(self) -> None:
        file = docx_with("A", "B", "C")
        before = file.to_bytes()
        self.assertEqual(texts(file.remove("/body/p[2]"), "/body")[:2], ["A", "C"])
        self.assertEqual(texts(file.move("/body/p[3]", index=0), "/body")[:3], ["C", "A", "B"])
        self.assertEqual(texts(file.move("/body/p[1]", after="/body/p[3]"), "/body")[:3], ["B", "C", "A"])
        self.assertEqual(texts(file.move("/body/p[3]", before="/body/p[1]"), "/body")[:3], ["C", "A", "B"])
        self.assertEqual(texts(file.move("/body/p[1]"), "/body")[:3], ["B", "C", "A"])
        self.assertEqual(texts(file.move("/body/p[2]", to="/body", index=0), "/body")[:3], ["B", "A", "C"])
        moved = file.move("/body/p[1]/r[1]", to="/body/p[2]")
        self.assertEqual(texts(moved, "/body/p[2]"), ["B", "A"])
        self.assertEqual(texts(file.swap("/body/p[1]", "/body/p[3]"), "/body")[:3], ["C", "B", "A"])
        self.assertUnchanged(file, before)

    def test_placement_arguments(self) -> None:
        file = docx_with("A")
        for call in (
            lambda: file.add("/body", K.Paragraph, index=0, after="/body/p[1]"),
            lambda: file.move("/body/p[1]", index=0, before="/body/p[1]"),
            lambda: file.add("/body", K.Paragraph, index=-1),
            lambda: file.move("/body/p[1]", index=-2),
        ):
            self.assertError(raised(call), L.PropertyError, E.InvalidArgument)
        error = raised(lambda: file.move("/body/p[1]", to="/body", after="/body/p[1]"))
        self.assertError(error, L.UnsupportedError, E.UnsupportedCapability)
        error = raised(lambda: file.add("/body", K.Paragraph, after="/body/p[@text=A]"))
        self.assertError(error, L.PathError, E.InvalidPath)


class OoxmlFollowUpTests(WriteAssertions):
    def test_story_marks_links_and_note_runs(self) -> None:
        """Story paragraphs, marks, level keys, links, note runs."""
        doc = L.create(F.Docx)
        doc, _ = doc.add("/body", K.Paragraph, {"text": "Body"})
        doc, _ = doc.add("/", K.Header, {"text": "Top"})
        doc, second = doc.add("/header[1]", K.Paragraph, {"text": "Second"})
        self.assertEqual(str(second), "/header[1]/p[2]")
        doc = doc.set(second, {"align": "center"})
        doc, mark = doc.add("/body/p[1]", K.Bookmark, {"name": "Mark", "text": "here"})
        doc, _ = doc.add("/body/p[1]", K.Page, {})
        doc, _ = doc.add("/numbering", K.AbstractNum, {"level0.format": "upperRoman"})
        reopened = self.assertReopens(doc)
        self.assertEqual(reopened.get(second, 0)["format"]["align"], "center")
        self.assertEqual(reopened.get(mark, 0)["format"]["name"], "Mark")
        self.assertEqual(reopened.get("/field[1]", 0)["format"]["instruction"], "PAGE")
        deck = L.create(F.Pptx)
        deck, _ = deck.add("/", K.Slide, {"layout": "Blank"})
        deck, shape = deck.add("/slide[1]", K.Shape, {"text": "Go", "width": "1in", "height": "1in", "link": "https://example.com/"})
        self.assertEqual(self.assertReopens(deck).get(shape, 0)["format"]["link"], "https://example.com/")
        book = L.create(F.Xlsx)
        book, note = book.add("/Sheet1", K.Comment, {"ref": "B2", "text": "Bold", "font.bold": True})
        self.assertEqual(self.assertReopens(book).get(note, 0)["format"]["font.bold"], True)


class XlsxVerbTests(WriteAssertions):
    def test_cells(self) -> None:
        file = L.create(F.Xlsx)
        before = file.to_bytes()
        changed = file.set("/sheet[1]/A1", {"value": 42})
        self.assertEqual(changed.get("/sheet[1]/A1", 0)["format"]["type"], "Number")
        self.assertEqual(cell_text(changed, "Sheet1!A1"), "42")
        formula = changed.set("/Sheet1/B1", {"formula": "SUM(A1:A5)"})
        self.assertEqual(formula.get("/sheet[1]/B1", 0)["format"]["formula"], "SUM(A1:A5)")
        text = file.set("/sheet[1]/A2", {"value": "hello"})
        self.assertEqual(cell_text(text, "/sheet[1]/A2"), "hello")
        self.assertUnchanged(file, before)
        self.assertEqual(cell_text(self.assertReopens(changed), "/sheet[1]/A1"), "42")

    def test_sheets(self) -> None:
        file = L.create(F.Xlsx)
        file, path = file.add("/", K.Sheet, {"name": "Two"})
        self.assertEqual(str(path), "/sheet[2]")
        names = sheet_names
        self.assertEqual(names(file), ["Sheet1", "Two"])
        self.assertEqual(names(file.move("/sheet[2]", index=0)), ["Two", "Sheet1"])
        self.assertEqual(names(file.swap("/sheet[1]", "/sheet[2]")), ["Two", "Sheet1"])
        self.assertEqual(names(file.remove("/sheet[2]")), ["Sheet1"])
        self.assertEqual(names(file.set("/sheet[2]", {"name": "Renamed"})), ["Sheet1", "Renamed"])


class PptxVerbTests(WriteAssertions):
    first: Path
    second: Path
    file: File

    def setUp(self) -> None:
        file = L.create(F.Pptx)
        # A blank layout: slides added from a layout with placeholders hold
        # those placeholders as shapes.
        layout = "Blank"
        file, self.first = file.add("/", K.Slide, {"layout": layout})
        file, self.second = file.add("/", K.Slide, {"layout": layout})
        self.file = file

    def slide_names(self, file: File) -> List[object]:
        return [file.get(path, 0)["format"]["name"] for path in child_paths(file, "/", "slide")]

    def test_slides(self) -> None:
        self.assertEqual((str(self.first), str(self.second)), ("/slide[1]", "/slide[2]"))
        error = raised(lambda: L.create(F.Pptx).add("/", K.Slide))
        self.assertError(error, L.PropertyError, E.MissingProperty)
        names = self.slide_names(self.file)
        self.assertEqual(self.slide_names(self.file.move("/slide[2]", index=0)), names[::-1])
        self.assertEqual(self.slide_names(self.file.swap("/slide[1]", "/slide[2]")), names[::-1])
        self.assertEqual(self.slide_names(self.file.remove("/slide[1]")), names[1:])
        hidden = self.file.set("/slide[2]", {"hidden": True})
        self.assertIs(hidden.get("/slide[2]", 0)["format"]["hidden"], True)

    def test_shapes(self) -> None:
        file, shape = self.file.add(self.first, K.Shape, {"text": "Box", "width": "2in", "height": "1in"})
        self.assertEqual(str(shape), "/slide[1]/shape[1]")
        self.assertEqual(file.get(shape, 0).get("text"), "Box")
        changed = file.set(shape, {"text": "Changed", "x": "1in"})
        view = changed.get(shape, 0)
        self.assertEqual((view.get("text"), view["format"]["x"]), ("Changed", "2.54cm"))
        self.assertEqual(child_paths(changed.remove(shape), self.first), [])
        self.assertEqual(self.assertReopens(changed).get(shape, 0).get("text"), "Changed")

    def test_smartart(self) -> None:
        # Typed SmartArt CRUD passes through unchanged.
        file, art = self.file.add(self.first, K.Smartart, {"layout": "process", "text": "Plan\n\tScope\nShip"})
        self.assertEqual(str(art), "/slide[1]/smartart[1]")
        view = file.get(art, 0)
        self.assertEqual((view.get("text"), view["format"]["layout"]), ("Plan\n\tScope\nShip", "process"))
        file, node = file.add(art, K.Node, {"text": "Learn"})
        self.assertEqual(str(node), "/slide[1]/smartart[1]/node[3]")
        file = file.set("/slide[1]/smartart[1]/node[1]/node[1]", {"text": "Size"})
        file = file.remove("/slide[1]/smartart[1]/node[2]")
        self.assertEqual(self.assertReopens(file).get(art, 0).get("text"), "Plan\n\tSize\nLearn")

    def test_theme_master_links_and_media(self) -> None:
        # Theme, master and layout names, hyperlinks and media.
        # "headingFont" is the registry's key; OfficeCLI's "majorFont"
        # spelling is accepted at run time but is no declared alias.
        theme = self.file.set("/theme", {"accent1": "FF0000", "headingFont": "Georgia"})
        view = self.assertReopens(theme).get("/theme", 0)["format"]
        self.assertEqual((view["accent1"], view["headingFont"]), ("#FF0000", "Georgia"))
        renamed = self.file.set("/slidemaster[1]", {"name": "Brand"})
        self.assertEqual(renamed.get("/slidemaster[1]", 0)["format"]["name"], "Brand")
        file, _ = self.file.add(self.first, K.Shape, {"text": "Docs", "width": "2in", "height": "1in"})
        file, link = file.add("/slide[1]/shape[1]", K.Hyperlink, {"link": "slide[2]", "tooltip": "Next"})
        self.assertEqual(str(link), "/slide[1]/shape[1]/hyperlink")
        self.assertEqual(self.assertReopens(file).get(link, 0)["format"]["link"], "slide[2]")
        file = file.remove(link)
        self.assertEqual(len(list(file.query("hyperlink"))), 0)
        png = (
            "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4"
            "nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC"
        )
        mp4 = "data:video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAG1wNDJpc29t"
        file, video = self.file.add(self.first, K.Video, {"src": mp4, "poster": png})
        self.assertEqual(str(video), "/slide[1]/video[1]")
        self.assertEqual(self.assertReopens(file).get(video, 0)["type"], "video")
        error = raised(lambda: self.file.add(self.first, K.Video, {"src": mp4}))
        self.assertError(error, L.PropertyError, E.MissingProperty)

    def test_shape_text_table_and_comment_edits(self) -> None:
        # Paragraph, run, table and row adds, removals, cell
        # properties and comment removal.
        file, shape = self.file.add(self.first, K.Shape, {"text": "alpha", "width": "2in", "height": "1in"})
        file, paragraph = file.add(shape, K.Paragraph, {"text": "beta", "bold": True})
        self.assertEqual(paragraph, Path.parse(str(shape) + "/paragraph[2]"))
        file, run = file.add(paragraph, K.Run, {"text": "!", "italic": True})
        self.assertEqual(run, Path.parse(str(paragraph) + "/run[2]"))
        reopened = self.assertReopens(file)
        self.assertEqual(reopened.get(paragraph, 0).get("text"), "beta!")
        self.assertEqual(reopened.get(run, 0)["format"]["italic"], True)
        file = file.remove(str(shape) + "/paragraph[1]")
        self.assertEqual(file.get(shape, 0).get("text"), "beta!")
        file, table = file.add(self.first, K.Table, {"data": "a,b;c,d"})
        file, row = file.add(table, K.Tr, {"c1": "e"})
        self.assertEqual(file.get(str(row) + "/tc[1]", 0).get("text"), "e")
        file = file.set(str(row) + "/tc[2]", {"fill": "accent1", "valign": "center"})
        cell = self.assertReopens(file).get(str(row) + "/tc[2]", 0)["format"]
        self.assertEqual((cell["fill"], cell["valign"]), ("accent1", "center"))
        file = file.remove(str(table) + "/tr[1]")
        self.assertEqual(file.get(table, 0)["format"]["rows"], 2)
        error = raised(lambda: file.remove(str(shape) + "/paragraph[1]"))
        self.assertError(error, L.UnsupportedError, E.UnsupportedCapability)


class XlsbVerbTests(WriteAssertions):
    def test_cells_and_sheets(self) -> None:
        file = L.create(F.Xlsb)
        changed = file.set("/sheet[1]/A1", {"value": 2})
        self.assertEqual(cell_text(changed, "/sheet[1]/A1"), "2")
        self.assertEqual(cell_text(changed.remove("/sheet[1]/A1"), "/sheet[1]/A1"), "(empty)")
        two, path = changed.add("/", K.Sheet, {"name": "Two"})
        self.assertEqual(str(path), "/sheet[2]")
        names = sheet_names
        self.assertEqual(names(two.move("/sheet[2]", index=0)), ["Two", "Sheet1"])
        self.assertEqual(names(two.swap("/sheet[1]", "/sheet[2]")), ["Two", "Sheet1"])
        self.assertEqual(names(two.remove("/sheet[2]")), ["Sheet1"])
        self.assertEqual(cell_text(self.assertReopens(changed), "/sheet[1]/A1"), "2")


class LegacyVerbTests(WriteAssertions):
    def test_doc_sets_paragraph_text(self) -> None:
        file = L.create(F.Doc)
        changed = file.set("/body/p[1]", {"text": "Hello DOC"})
        self.assertEqual(changed.get("/body/p[1]", 0).get("text"), "Hello DOC")
        self.assertIn("Hello DOC", self.assertReopens(changed).text())

    def test_xls_cells_and_sheet_names(self) -> None:
        file = L.create(F.Xls).set("/sheet[1]/A1", {"value": 7})
        self.assertEqual(cell_text(file, "/sheet[1]/A1"), "7")
        self.assertEqual(file.set("/sheet[1]", {"name": "Data"}).get("/sheet[1]", 0).get("preview"), "Data")
        self.assertEqual(cell_text(file.remove("/sheet[1]/A1"), "/sheet[1]/A1"), "")
        self.assertEqual(cell_text(self.assertReopens(file), "/sheet[1]/A1"), "7")

    def test_ppt_shapes_and_slides(self) -> None:
        file = L.open(fixture(EDITABLE_PPT))
        changed = file.set("/slide[1]/shape[3]", {"text": "x", "x": "1in"})
        view = changed.get("/slide[1]/shape[3]", 0)
        self.assertEqual((view.get("text"), view["format"]["x"]), ("x", "2.54cm"))
        self.assertEqual(self.assertReopens(changed).get("/slide[1]/shape[3]", 0), view)
        show = L.open(fixture(SLIDESHOW_PPT))
        titles = [show.get(path, 0).get("preview") for path in child_paths(show, "/", "slide")]
        order = slide_previews
        self.assertEqual(order(show.move("/slide[2]", index=0)), titles[::-1])
        self.assertEqual(order(show.swap("/slide[1]", "/slide[2]")), titles[::-1])
        self.assertEqual(order(show.remove("/slide[2]")), titles[:1])
        # PowerPoint-authored text of another length: the
        # title is slide-list text, the subtitle has paragraphs.
        retitled = show.set("/slide[1]/shape[1]", {"text": "A longer replacement title"})
        self.assertEqual(retitled.get("/slide[1]/shape[1]", 0).get("text"), "A longer replacement title")
        self.assertEqual(self.assertReopens(retitled).get("/slide[1]", 0).get("preview"), "A longer replacement title")
        # A body with several formatting runs takes a text of another
        # length as its minimal edit: the replaced span takes the run it
        # starts in, and every other run, paragraph and shape is unchanged.
        subtitle = "/slide[1]/shape[2]"
        runs = (subtitle + "/paragraph[1]/run[1]", subtitle + "/paragraph[3]/run[1]")
        before = [show.get(run, 0)["format"] for run in runs]
        shortened = show.set(subtitle + "/paragraph[3]", {"text": "x"})
        self.assertEqual(texts(shortened, subtitle), ["Subtitle of the first slide", "", "x"])
        self.assertEqual(texts(shortened, "/slide[1]")[0], texts(show, "/slide[1]")[0])
        for read in (shortened, self.assertReopens(shortened)):
            self.assertEqual([read.get(run, 0).get("text") for run in runs], ["Subtitle of the first slide", "x"])
            self.assertEqual([read.get(run, 0)["format"] for run in runs], before)
            missing = raised(functools.partial(read.get, subtitle + "/paragraph[3]/run[2]", 0))
            self.assertError(missing, L.PathError, E.PathNotFound)
        # A replaced span that crosses a run boundary (and the paragraph
        # breaks between the runs) takes the run it starts in; the text after
        # it keeps the run it ends in.
        crossed = show.set(subtitle, {"text": "Subtitle of the first X is in italic green"})
        joined = (subtitle + "/paragraph[1]/run[1]", subtitle + "/paragraph[1]/run[2]")
        for read in (crossed, self.assertReopens(crossed)):
            self.assertEqual(texts(read, subtitle), ["Subtitle of the first X is in italic green"])
            self.assertEqual([read.get(run, 0).get("text") for run in joined], ["Subtitle of the first X", " is in italic green"])
            self.assertEqual([read.get(run, 0)["format"] for run in joined], before)
        # A text set that would remove a date field is refused.
        error = raised(lambda: L.open(fixture(FIELD_PPT)).set("/slide[1]/shape[1]", {"text": "x"}))
        self.assertError(error, L.UnsupportedError, E.UnsupportedCapability)
        # Blank slides, paragraphs and speaker notes.
        added, path = show.add("/", K.Slide, index=0)
        self.assertEqual((str(path), order(added)), ("/slide[1]", ["(untitled)", *titles]))
        notes = L.open(fixture(NOTES_PPT))
        line = notes.set("/slide[1]/shape[2]/paragraph[2]", {"text": "Rewritten line"})
        self.assertEqual(line.get("/slide[1]/shape[2]/paragraph[2]", 0).get("text"), "Rewritten line")
        noted = notes.set("/slide[1]/notes", {"text": "New notes"})
        self.assertEqual(noted.get("/slide[1]/notes", 0).get("text"), "New notes")
        self.assertEqual(self.assertReopens(noted).get("/slide[1]/notes", 0).get("text"), "New notes")


class RtfVerbTests(WriteAssertions):
    def test_add_and_set(self) -> None:
        file = L.create(F.Rtf)
        file, first = file.add("/body", K.Paragraph, {"text": "One"})
        file, second = file.add("/body", K.Paragraph, {"text": "Two"})
        file, run = file.add(first, K.Run, {"text": " more"})
        self.assertEqual((str(first), str(second), str(run)), ("/body/p[1]", "/body/p[2]", "/body/p[1]/r[2]"))
        self.assertEqual(texts(file, "/body"), ["One more", "Two"])
        self.assertEqual(file.set(first, {"align": "center"}).get(first, 0)["format"]["align"], "center")
        self.assertIs(file.set(str(first) + "/r[1]", {"bold": True}).get(str(first) + "/r[1]", 0)["format"]["bold"], True)
        self.assertEqual(self.assertReopens(file).text(), file.text())

    def test_structure(self) -> None:
        file = L.open_bytes(RTF_INPUT)
        self.assertEqual(texts(file.remove("/body/p[2]"), "/body"), ["First", "Third", "Fourth"])
        self.assertEqual(texts(file.move("/body/p[4]", index=0), "/body"), ["Fourth", "First", "Second", "Third"])
        self.assertEqual(texts(file.swap("/body/p[1]", "/body/p[4]"), "/body"), ["Fourth", "Second", "Third", "First"])


class OdtVerbTests(WriteAssertions):
    """ODT writes through the leaf body edits."""

    def test_round_trip(self) -> None:
        source = L.open(fixture("odf/corpus/writer-table.odt"))
        before = source.to_bytes()
        file, path = source.add("/body", K.Paragraph, {"text": "Added  text"})
        self.assertTrue(str(path).startswith("/body/p["), path)
        file = file.set(path, {"align": "center", "bold": True})
        file = file.set("/body/tbl[1]/tr[1]/tc[1]", {"text": "cell"})
        file = file.set("/metadata", {"title": "Round trip"})
        reopened = self.assertReopens(file)
        self.assertEqual(reopened.get(path, 0).get("text"), "Added  text")
        self.assertEqual(reopened.get(path, 0)["format"]["align"], "center")
        self.assertIs(reopened.get(path, 0)["format"]["bold"], True)
        self.assertEqual(reopened.get("/body/tbl[1]/tr[1]/tc[1]", 0).get("text"), "cell")
        self.assertEqual(reopened.get("/metadata", 0)["format"]["title"], "Round trip")
        self.assertUnchanged(source, before)

    def test_structure_and_create(self) -> None:
        file = L.create(F.Odt)
        for text in ("a", "b", "c"):
            file, _ = file.add("/body", K.Paragraph, {"text": text})
        self.assertEqual(texts(file.remove("/body/p[2]"), "/body"), ["a", "c"])
        self.assertEqual(texts(file.move("/body/p[3]", index=0), "/body"), ["c", "a", "b"])
        self.assertEqual(texts(file.swap("/body/p[1]", "/body/p[3]"), "/body"), ["c", "b", "a"])
        batched = file.batch(
            [
                {"command": "set", "path": f"/body/p[{index}]", "props": {"italic": True}}
                for index in (1, 2, 3)
            ]
        ).file
        self.assertIs(batched.get("/body/p[3]", 0)["format"]["italic"], True)


class OdpVerbTests(WriteAssertions):
    """ODP writes through checked scene splices."""

    def test_round_trip(self) -> None:
        file = L.open(fixture(ODP_INPUT))
        before = file.to_bytes()
        titles = [file.get(path, 0).get("preview") for path in child_paths(file, "/", "slide")]
        changed = file.set("/slide[1]/shape[1]", {"text": "Retitled", "width": "20cm"})
        view = changed.get("/slide[1]/shape[1]", 0)
        self.assertEqual((view.get("text"), view["format"]["width"]), ("Retitled", "20cm"))
        added, path = changed.add_dynamic("/slide[2]", TEXTBOX, {"text": "Box", "width": "4cm", "height": "2cm"})
        self.assertEqual(str(path), "/slide[2]/shape[2]")
        order = slide_previews
        self.assertEqual(order(file.swap("/slide[1]", "/slide[2]"))[:2], [titles[1], titles[0]])
        self.assertEqual(order(file.move("/slide[3]", index=0))[0], titles[2])
        self.assertEqual(len(order(file.remove("/slide[2]"))), len(titles) - 1)
        noted = added.set("/metadata", {"title": "ODP deck"})
        reopened = self.assertReopens(noted)
        self.assertEqual(reopened.get("/slide[1]/shape[1]", 0).get("text"), "Retitled")
        self.assertEqual(reopened.get(path, 0).get("text"), "Box")
        self.assertEqual(reopened.get("/", 0)["format"]["title"], "ODP deck")
        self.assertUnchanged(file, before)
        with tempfile.TemporaryDirectory() as directory:
            target = os.path.join(directory, "deck.odp")
            noted.save_as(target)
            self.assertEqual(L.open(target).get(path, 0).get("text"), "Box")


class FlatOdfTests(WriteAssertions):
    """Flat ODF: .fodt opens, and every flat family edits its
    packaged projection and republishes into the flat bytes."""

    def test_flat_text_paragraph_round_trip(self) -> None:
        source = L.open(fixture("odf/odt/title-field-invalidate.fodt"))
        before = source.to_bytes()
        paths = [node["path"] for node in source.query("p")]
        target = next(p for p in paths if source.get(p, 0).get("text") == "body text")
        edited = source.set(target, {"text": "new body"})
        published = edited.to_bytes()
        self.assertEqual(published, before.replace(b">body text<", b">new body<"))
        self.assertEqual(L.open_bytes(published).get(target, 0).get("text"), "new body")
        self.assertUnchanged(source, before)

    def test_flat_drawing_and_moves_across_object_formats(self) -> None:
        drawing = L.open(fixture("libreoffice-core/xmloff/qa/unit/data/tdf161327_LatheEndAngle.fodg"))
        renamed = drawing.set("/page[1]", {"name": "Flat"})
        self.assertEqual(L.open_bytes(renamed.to_bytes()).get("/page[1]", 0)["format"]["name"], "Flat")
        # Object-format verbs are element-level.
        chart = L.create(F.Odc)
        for values in ("t.B2:B5", "t.C2:C5"):
            chart, _ = chart.add("/", K.Series, {"values": values})
        swapped = chart.swap("/series[1]", "/series[2]")
        self.assertEqual(swapped.get("/series[1]", 0)["format"]["values"], "t.C2:C5")


class OdfObjectTests(WriteAssertions):
    """ODF object formats: producer drawing structure, the
    metadata family and typed chart writes."""

    def test_producer_drawing_structure_and_metadata(self) -> None:
        source = L.open(fixture("libreoffice-core/desktop/qa/data/3page.odg"))
        before = source.to_bytes()
        file, path = source.add("/", K.Page, {"name": "Front"}, index=0)
        self.assertEqual(str(path), "/page[1]")
        def name(file: File, path: str | Path) -> object:
            return file.get(path, 0)["format"]["name"]

        moved = file.move("/page[1]", index=3)
        self.assertEqual(name(moved, "/page[4]"), "Front")
        swapped = moved.swap("/page[1]", "/page[2]")
        self.assertEqual(name(swapped, "/page[1]"), "page2")
        removed = swapped.remove("/page[4]")
        noted = removed.set("/metadata", {"title": "Drawing", "author": "Ada"})
        reopened = self.assertReopens(noted)
        self.assertEqual(metadata(reopened).get("title"), "Drawing")
        self.assertEqual(reopened.get("/", 0)["format"]["pageCount"], 3)
        self.assertUnchanged(source, before)
        batched = source.batch(
            [
                {"command": "set", "path": f"/page[{index}]", "props": {"name": f"P{index}"}}
                for index in (1, 2, 3)
            ]
        ).file
        self.assertEqual(name(batched, "/page[3]"), "P3")

    def test_typed_chart_and_fresh_image(self) -> None:
        chart = L.create(F.Odc).set("/", {"title": "Sales", "chartType": "bar"})
        chart, path = chart.add("/", K.Series, {"values": "local-table.B2:B5"})
        self.assertEqual(str(path), "/series[1]")
        reopened = self.assertReopens(chart)
        self.assertEqual(reopened.get("/", 0)["format"]["title"], "Sales")
        self.assertEqual(reopened.get("/series[1]", 0)["format"]["values"], "local-table.B2:B5")
        image = L.create(F.Odi).set("/frame[1]", {"x": "1cm", "y": "1cm", "width": "4cm", "height": "3cm"})
        self.assertEqual(self.assertReopens(image).get("/frame[1]", 0)["format"]["width"], "4cm")


    def test_xlsx_worksheet_features(self) -> None:
        """Notes, conditional formats, validations and links."""
        book = L.create(F.Xlsx)
        book, note = book.add("/Sheet1", K.Comment, {"ref": "B2", "text": "Check", "author": "Ann"})
        self.assertEqual(str(note), "/sheet[1]/comment[1]")
        book, rule = book.add(
            "/Sheet1",
            K.ConditionalFormatting,
            {"type": "cellIs", "ref": "A2:A11", "operator": "greaterThan", "value": "80", "fill": "C6EFCE"},
        )
        self.assertEqual(str(rule), "/sheet[1]/cf[1]")
        book, _ = book.add("/Sheet1", K.DataValidation, {"type": "list", "ref": "C2:C9", "formula1": "a,b"})
        book = book.set("/Sheet1/D4", {"value": "Repo", "link": "https://example.test/"})
        reopened = self.assertReopens(book)
        self.assertEqual(reopened.get("/Sheet1/comment[1]", 0)["format"]["author"], "Ann")
        self.assertEqual(reopened.get("/Sheet1/cf[1]", 0)["format"]["type"], "cellIs")
        self.assertEqual(reopened.get("/Sheet1/dataValidation[1]", 0)["format"]["formula1"], '"a,b"')
        self.assertEqual(reopened.get("/Sheet1/hyperlink[1]", 0)["format"]["url"], "https://example.test/")

    def test_xlsb_worksheet_features(self) -> None:
        """XLSB takes the XLSX worksheet-feature vocabulary."""
        book = L.create(F.Xlsb)
        book, note = book.add("/Sheet1", K.Comment, {"ref": "B2", "text": "Check", "author": "Ann"})
        self.assertEqual(str(note), "/sheet[1]/comment[1]")
        book, rule = book.add(
            "/Sheet1",
            K.ConditionalFormatting,
            {"type": "cellIs", "ref": "A2:A11", "operator": "greaterThan", "value": "80", "fill": "C6EFCE"},
        )
        self.assertEqual(str(rule), "/sheet[1]/cf[1]")
        book, _ = book.add("/Sheet1", K.DataValidation, {"type": "list", "ref": "C2:C9", "formula1": "a,b"})
        book, _ = book.add("/Sheet1/D4", K.Hyperlink, {"url": "https://example.test/"})
        book, _ = book.add("/Sheet1", K.Rowbreak, {"row": 10})
        reopened = self.assertReopens(book)
        self.assertEqual(reopened.get("/Sheet1/comment[1]", 0)["format"]["author"], "Ann")
        self.assertEqual(reopened.get("/Sheet1/cf[1]", 0)["format"]["type"], "cellIs")
        self.assertEqual(reopened.get("/Sheet1/dataValidation[1]", 0)["format"]["formula1"], '"a,b"')
        self.assertEqual(reopened.get("/Sheet1/hyperlink[1]", 0)["format"]["url"], "https://example.test/")
        self.assertEqual(reopened.get("/Sheet1/rowbreak[1]", 0)["format"]["row"], 10)

    def test_xls_worksheet_features(self) -> None:
        """XLS takes the XLSX worksheet-feature vocabulary."""
        book = L.create(F.Xls)
        book, note = book.add("/Sheet1", K.Comment, {"ref": "B2", "text": "Check", "author": "Ann"})
        self.assertEqual(str(note), "/sheet[1]/comment[1]")
        book, rule = book.add(
            "/Sheet1",
            K.ConditionalFormatting,
            {"type": "cellIs", "ref": "A2:A11", "operator": "greaterThan", "value": "80", "fill": "00FF00"},
        )
        self.assertEqual(str(rule), "/sheet[1]/cf[1]")
        book, _ = book.add("/Sheet1", K.DataValidation, {"type": "list", "ref": "C2:C9", "formula1": "a,b"})
        book, _ = book.add("/Sheet1/D4", K.Hyperlink, {"url": "https://example.test/"})
        book, _ = book.add("/Sheet1", K.Rowbreak, {"row": 10})
        reopened = self.assertReopens(book)
        self.assertEqual(reopened.get("/Sheet1/comment[1]", 0)["format"]["author"], "Ann")
        self.assertEqual(reopened.get("/Sheet1/cf[1]", 0)["format"]["type"], "cellIs")
        self.assertEqual(reopened.get("/Sheet1/dataValidation[1]", 0)["format"]["formula1"], '"a,b"')
        self.assertEqual(reopened.get("/Sheet1/hyperlink[1]", 0)["format"]["url"], "https://example.test/")
        self.assertEqual(reopened.get("/Sheet1/rowbreak[1]", 0)["format"]["row"], 10)

    def test_ods_worksheet_features(self) -> None:
        """ODS takes the XLSX worksheet-feature vocabulary."""
        book = L.open(fixture("odf/corpus/calc-two-sheets.ods"))
        book, rule = book.add(
            "/sheet1",
            K.ConditionalFormatting,
            {"type": "cellIs", "ref": "A2:A11", "operator": "greaterThan", "value": "80", "fill": "00FF00"},
        )
        self.assertEqual(str(rule), "/sheet[1]/cf[1]")
        book, _ = book.add("/sheet1", K.DataValidation, {"type": "list", "ref": "C2:C3", "formula1": "a,b"})
        book, _ = book.add("/sheet1/A1", K.Hyperlink, {"url": "https://example.test/"})
        book, _ = book.add("/sheet1", K.Rowbreak, {"row": 2})
        reopened = self.assertReopens(book)
        self.assertEqual(reopened.get("/sheet1/cf[1]", 0)["format"]["type"], "cellIs")
        self.assertEqual(reopened.get("/sheet1/dataValidation[1]", 0)["format"]["formula1"], '"a,b"')
        self.assertEqual(reopened.get("/sheet1/hyperlink[1]", 0)["format"]["url"], "https://example.test/")
        self.assertEqual(reopened.get("/sheet1/rowbreak[1]", 0)["format"]["row"], 2)


class CapabilityAgreementTests(WriteAssertions):
    """A write verb the report marks unsupported raises its code."""

    CALLS: Dict[VerbName, Callable[[File], object]] = {
        "set": lambda file: file.set("/", {"text": "x"}),
        "add": lambda file: file.add("/", K.Paragraph),
        "remove": lambda file: file.remove("/x[1]"),
        "move": lambda file: file.move("/x[1]", index=0),
        "swap": lambda file: file.swap("/x[1]", "/x[2]"),
        "batch": lambda file: file.batch([{"command": "set", "path": "/x[1]", "props": {"text": "x"}}]),
        "save": lambda file: file.to_bytes(),
    }

    def files(self) -> Iterator[Tuple[str, File]]:
        for format in CREATABLE:
            yield format.value, L.create(format)
        for relative, name in READ_ONLY:
            yield name, L.open(fixture(relative))

    def test_unsupported_verbs_raise_the_reported_code(self) -> None:
        seen: set[str] = set()
        for name, file in self.files():
            verbs = file.capabilities()["verbs"]
            for verb, call in self.CALLS.items():
                if verbs[verb]["supported"]:
                    continue
                seen.add(name)
                with self.subTest(format=name, verb=verb):
                    error = raised(lambda: call(file))
                    self.assertIsInstance(error, L.UnsupportedError)
                    self.assertEqual(error.code.value, verbs[verb].get("code"))
        # DOC, PPT, XLS, ODS, ODT, ODP, OTH and ODM and the ODF object
        # formats support every write verb; object-format gaps are element-level.

    def test_read_only_formats_refuse_every_write(self) -> None:
        for relative, name in READ_ONLY:
            file = L.open(fixture(relative))
            for verb, call in self.CALLS.items():
                with self.subTest(format=name, verb=verb):
                    self.assertIsInstance(raised(lambda: call(file)), L.UnsupportedError)
            with self.subTest(format=name, verb="edit"):
                self.assertIsInstance(raised(lambda: file.edit(lambda tx: None)), L.UnsupportedError)


class OdsRoundTripTests(WriteAssertions):
    """ODS writes through the unified layer."""

    def test_cells_sheets_and_metadata_round_trip(self) -> None:
        source = L.open(fixture("odf/corpus/calc-two-sheets.ods"))
        before = source.to_bytes()
        file = source.set("/sheet1/B2", {"value": 42})
        file = file.set("/sheet1/E5", {"text": "new"})
        file, path = file.add("/", K.Sheet, {"name": "Extra"})
        self.assertEqual(str(path), "/sheet[3]")
        file = file.set("/metadata", {"title": "Budget"})
        self.assertUnchanged(source, before)
        reopened = self.assertReopens(file)
        self.assertEqual(cell_text(reopened, "/sheet1/B2"), "42")
        self.assertEqual(cell_text(reopened, "/sheet1/E5"), "new")
        self.assertEqual(metadata(reopened).get("title"), "Budget")
        with tempfile.TemporaryDirectory() as directory:
            target = os.path.join(directory, "out.ods")
            file.save_as(target)
            self.assertEqual(cell_text(L.open(target), "/Extra/A1"), "")
        styled = source.set("/sheet1/A1", {"font.bold": True})
        self.assertTrue(self.assertReopens(styled).get("/sheet1/A1", 0)["format"]["font.bold"])
        self.assertError(
            raised(lambda: source.set("/sheet1/A1", cast(Props, {"font.missing": True}))),
            L.PropertyError,
            E.UnsupportedProperty,
        )


# ---------------------------------------------------------------------------
# Properties
# ---------------------------------------------------------------------------


class PropsTests(WriteAssertions):
    def test_dict_equals_the_officecli_string_list(self) -> None:
        # OfficeCLI's "key=value" list is a wire form of batch JSON; it sets
        # what the dict sets.
        file = docx_with("a")
        listed = json.dumps(
            [{"command": "set", "path": "/body/p[1]/r[1]", "props": ["bold=true", "size=14", "color=FF0000"]}]
        )
        self.assertEqual(
            file.set("/body/p[1]/r[1]", {"bold": True, "size": 14, "color": "FF0000"}).to_bytes(),
            file.batch(listed).file.to_bytes(),
        )

    def test_a_string_list_is_no_props_argument(self) -> None:
        file = docx_with("a")
        for props in (["italic=true"], ("italic=true",)):
            with self.subTest(props=props):
                error = raised(lambda: file.set("/body/p[1]/r[1]", cast(Props, props)))
                self.assertError(error, L.PropertyError, E.InvalidArgument)

    def test_typed_lengths_and_colours(self) -> None:
        file = docx_with("a")
        typed = file.set("/body/p[1]/r[1]", {"size": L.Length.from_points(14), "color": L.RGBColor(255, 0, 0)})
        text = file.set("/body/p[1]/r[1]", {"size": "14pt", "color": "FF0000"})
        self.assertEqual(typed.to_bytes(), text.to_bytes())

    def test_dotted_keys(self) -> None:
        file = docx_with("a").set("/body/p[1]/r[1]", {"font.latin": "Arial", "lang.latin": "en-US"})
        run = file.get("/body/p[1]/r[1]", 0)["format"]
        self.assertEqual((run["font.latin"], run["lang.latin"]), ("Arial", "en-US"))

    def test_property_errors(self) -> None:
        file = docx_with("a")
        cases: Tuple[Tuple[object, ErrorCode, Optional[str]], ...] = (
            ({"bolld": True}, E.UnsupportedProperty, "did you mean 'bold'?"),
            ({"bold": "maybe"}, E.InvalidValue, None),
            ({"bold": [1]}, E.InvalidValue, None),
            ({"size": 2**200}, E.InvalidValue, None),
            ({"size": object()}, E.InvalidValue, None),
            ({1: True}, E.InvalidArgument, None),
            (["bold"], E.InvalidArgument, None),
            ([1], E.InvalidArgument, None),
            (5, E.InvalidArgument, None),
        )
        for props, code, suggestion in cases:
            with self.subTest(props=props):
                error = raised(lambda: file.set("/body/p[1]/r[1]", cast(Props, props)))
                self.assertError(error, L.PropertyError, code, suggestion)
                self.assertIsInstance(error, ValueError)

    def test_typed_values(self) -> None:
        cell = L.create(F.Xlsx)
        cases: Tuple[Tuple[int | float | str | bool, str], ...] = ((7, "7"), (2.5, "2.5"), ("x", "x"), (True, "TRUE"))
        for value, text in cases:
            with self.subTest(value=value):
                self.assertEqual(cell_text(cell.set("/sheet[1]/A1", {"value": value}), "/sheet[1]/A1"), text)


# ---------------------------------------------------------------------------
# Patches
# ---------------------------------------------------------------------------


class PatchTests(WriteAssertions):
    """``Commit.patch``: ``apply``, ``inverse`` and ``is_noop``, as Rust's
    ``transaction::Patch``."""

    def assertRoundTrip(self, source: File, commit: Commit[T]) -> None:
        """The patch replays onto ``source``, its inverse restores it, and
        a separately opened equal-content source is also accepted."""
        before, after = source.to_bytes(), commit.file.to_bytes()
        patch = the_patch(commit)
        self.assertIsInstance(patch, L.Patch)
        self.assertFalse(patch.is_noop())
        self.assertEqual(patch.apply(source).to_bytes(), after)
        self.assertEqual(patch.inverse().apply(commit.file).to_bytes(), before)
        self.assertEqual(patch.inverse().inverse().apply(source).to_bytes(), after)
        reopened = L.open_bytes(before)
        try:
            self.assertEqual(patch.apply(reopened).to_bytes(), after)
        finally:
            reopened.close()
        for stale, target in ((patch, commit.file), (patch.inverse(), source)):

            def replay(stale: Patch = stale, target: File = target) -> File:
                return stale.apply(target)

            error = raised(replay)
            self.assertIsInstance(error, L.LitchiError)
            self.assertEqual(error.code, E.InvalidInput)
        self.assertUnchanged(source, before)
        self.assertUnchanged(commit.file, after)

    def test_an_edit_patch_spans_every_run(self) -> None:
        # `add` and the reads close a run: this edit runs three Rust
        # transactions, and its one Patch replays and undoes all three.
        file = docx_with("A")
        with file.edit() as tx:
            path = tx.add("/body", K.Paragraph, {"text": "B"})
            tx.set(path, {"align": "center"})
            self.assertEqual(tx.get("/body/p[2]", 0).get("text"), "B")
            tx.swap("/body/p[1]", "/body/p[2]")
        commit = tx.commit()
        self.assertEqual(texts(commit.file, "/body")[:2], ["B", "A"])
        self.assertRoundTrip(file, commit)
        self.assertRegex(repr(commit.patch), r"<Patch: noop=False>")

    def test_closure_batch_and_apply_patches(self) -> None:
        file = docx_with("A", "B")
        self.assertRoundTrip(file, file.edit(lambda tx: tx.set("/body/p[1]", {"align": "right"})))
        self.assertRoundTrip(
            file,
            file.batch([
                {"command": "set", "path": "/body/p[1]/r[1]", "props": {"bold": True}},
                {"command": "remove", "path": "/body/p[2]"},
            ]),
        )
        self.assertRoundTrip(
            file, file.apply({"command": "set", "path": "/body/p[2]/r[1]", "props": {"italic": True}})
        )

    def test_a_noop_patch(self) -> None:
        file = docx_with("A")
        commit = file.edit(lambda tx: None)
        self.assertFalse(commit.changed)
        self.assertTrue(the_patch(commit).is_noop())
        self.assertTrue(the_patch(commit).inverse().is_noop())
        self.assertEqual(the_patch(commit).apply(file).to_bytes(), file.to_bytes())

    def test_a_closed_file_refuses_a_patch(self) -> None:
        file = docx_with("A")
        commit = file.edit(lambda tx: tx.set("/body/p[1]", {"align": "right"}))
        source = L.open_bytes(file.to_bytes())
        source.close()
        error = raised(lambda: the_patch(commit).apply(source))
        self.assertIsInstance(error, L.LitchiError)

    def test_a_numbers_swap_patch(self) -> None:
        # A Numbers sheet swap, and its inverse.
        workbook = L.create(F.Numbers)
        workbook, _ = workbook.add("/", K.Sheet, {"name": "Second"})
        commit = workbook.edit(lambda tx: tx.swap("/sheet[1]", "/sheet[2]"))
        self.assertEqual(commit.file.get("/sheet[1]", 0)["format"]["name"], "Second")
        self.assertRoundTrip(workbook, commit)
        with self.assertRaises(L.UnsupportedError):
            workbook.swap("/sheet[1]/table[1]/row[1]", "/sheet[1]/table[1]/row[2]")


# ---------------------------------------------------------------------------
# Batches
# ---------------------------------------------------------------------------


def set_items(count: int, column: str = "A") -> List[SetItem]:
    return [
        {"command": "set", "path": f"/sheet[1]/{column}{row + 1}", "props": {"value": row}}
        for row in range(count)
    ]


#: A set whose sheet does not exist.
MISSING_SHEET: SetItem = {"command": "set", "path": "/sheet[9]/A1", "props": {"value": 1}}


class BatchTests(WriteAssertions):
    def test_results_and_commit(self) -> None:
        file = docx_with("A")
        items: List[BatchItem] = [
            {"command": "add", "parent": "/body", "type": "paragraph", "props": {"text": "B"}},
            # OfficeCLI's wire spellings: the "op" alias, keys in any case,
            # and props as a "key=value" list.
            cast(BatchItem, {"op": "set", "path": "/body/p[2]/r[1]", "props": {"italic": True}}),
            cast(BatchItem, {"Command": "SET", "Path": "/body/p[1]", "Props": ["align=center"]}),
            {"command": "meta", "dumpVersion": 2},
        ]
        commit = file.batch(items)
        self.assertIsInstance(commit, L.Commit)
        self.assertTrue(commit.changed)
        self.assertEqual(commit.operations, 3)
        self.assertIsNone(commit.value)
        self.assertEqual(
            [outcome(result) for result in results(commit)],
            [
                (0, True, True, "/body/p[2]", None),
                (1, True, True, None, None),
                (2, True, True, None, None),
                (3, True, False, None, None),
            ],
        )
        for result in results(commit):
            self.assertIsInstance(result, ItemResult)
            self.assertEqual((result.code, result.error, result.suggestion), (None, None, None))
        self.assertEqual(texts(commit.file, "/body")[:2], ["A", "B"])
        self.assertEqual(repr(commit), "<Commit: changed=True, operations=3>")
        self.assertEqual(texts(file.batch(json.dumps(items)).file, "/body")[:2], ["A", "B"])

    def test_one_batch_equals_the_same_sets_one_by_one(self) -> None:
        file = L.create(F.Xlsx)
        one_by_one = file
        for item in set_items(20):
            one_by_one = one_by_one.set(item["path"], item["props"])
        batch = file.batch(set_items(20)).file
        self.assertEqual(batch.to_bytes(), one_by_one.to_bytes())

    def test_json_text_and_bytes_equal_dict_items(self) -> None:
        file = L.create(F.Xlsx)
        expected = file.batch(set_items(10)).file.to_bytes()
        text = json.dumps(set_items(10))
        self.assertEqual(file.batch(text).file.to_bytes(), expected)
        self.assertEqual(file.batch(text.encode()).file.to_bytes(), expected)
        self.assertEqual(file.batch(tuple(set_items(10))).file.to_bytes(), expected)

    def test_atomic_failure_changes_nothing(self) -> None:
        file = L.create(F.Xlsx)
        before = file.to_bytes()
        items: List[BatchItem] = [*set_items(3), MISSING_SHEET]
        error = raised(lambda: file.batch(items))
        self.assertError(error, L.PathError, E.PathNotFound)
        self.assertEqual(error.item, 3)
        self.assertUnchanged(file, before)

    def test_best_effort_reports_failed_items(self) -> None:
        file = L.create(F.Xlsx)
        items: List[BatchItem] = [set_items(1)[0], MISSING_SHEET]
        commit = file.batch(items, mode=BatchMode.BestEffort)
        self.assertEqual(outcome(results(commit)[0]), (0, True, True, None, None))
        failed = results(commit)[1]
        self.assertEqual((failed.index, failed.success, failed.code), (1, False, E.PathNotFound))
        self.assertIsNone(failed.changed)
        self.assertTrue(failed.error)
        self.assertIsInstance(failed.suggestion, (str, type(None)))
        self.assertEqual(cell_text(commit.file, "/sheet[1]/A1"), "0")
        self.assertEqual(file.batch(items, mode=BatchMode.parse("BestEffort")).results, commit.results)

    def test_malformed_items(self) -> None:
        file = L.create(F.Xlsx)
        cases: Tuple[object, ...] = (
            [{"command": "set", "path": "/sheet[1]/A1", "PATH": "/x"}],  # repeated
            [{"command": "set", "op": "set"}],  # command and its alias
            [{"command": "set", "bogus": 1}],  # unknown key
            [{"command": "set", "path": 5}],  # wrong type
            [{"command": "add", "parent": "/", "type": "sheet", "index": 2**40}],  # not i32
            [{"command": "set", "path": "/sheet[1]/A1", "props": {"value": object()}}],
            [{"path": "/sheet[1]/A1"}],  # no command
            [1],
            "[{",
            b"{}",
        )
        for items in cases:
            with self.subTest(items=items if not isinstance(items, list) else repr(items)[:60]):
                error = raised(lambda: file.batch(cast(Sequence[BatchItem], items)))
                self.assertError(error, L.PropertyError, E.CorruptBatch)
        bogus = cast(BatchItem, {"command": "set", "bogus": 1})
        error = raised(lambda: file.batch([*set_items(2), bogus]))
        self.assertEqual(error.item, 2)

    def test_argument_and_command_errors(self) -> None:
        file = L.create(F.Xlsx)
        error = raised(lambda: file.batch(set_items(1), mode=cast(BatchMode, "eager")))
        self.assertError(error, L.PropertyError, E.InvalidArgument)
        error = raised(lambda: BatchMode.parse("eager"))
        self.assertError(error, L.PropertyError, E.InvalidArgument)
        # A value that is neither a sequence of items nor JSON text.
        for items in ({"command": "set"}, 5):
            with self.subTest(items=items):
                error = raised(lambda: file.batch(cast(Sequence[BatchItem], items)))
                self.assertError(error, L.PropertyError, E.InvalidArgument)
        error = raised(lambda: file.apply(cast(BatchItem, {"command": "frobnicate"})))
        self.assertError(error, L.UnsupportedError, E.UnsupportedCommand)
        error = raised(lambda: file.apply(cast(BatchItem, {"command": "set"})))
        self.assertError(error, L.PropertyError, E.MissingArgument)
        error = raised(lambda: file.apply(cast(BatchItem, {"command": "get", "path": "/"})))
        self.assertError(error, L.UnsupportedError, E.UnsupportedCapability)

    def test_operation_limit(self) -> None:
        error = raised(lambda: L.create(F.Xlsx).batch(set_items(10_001)))
        self.assertError(error, L.LitchiError, E.LimitExceeded)

    def test_apply(self) -> None:
        file = L.create(F.Xlsx)
        commit = file.apply({"command": "set", "path": "/sheet[1]/A1", "props": {"value": 3}})
        self.assertEqual([outcome(result) for result in results(commit)], [(0, True, True, None, None)])
        self.assertEqual(cell_text(commit.file, "/sheet[1]/A1"), "3")
        added = file.apply({"command": "add", "parent": "/", "type": "sheet", "props": {"name": "B"}})
        self.assertEqual(str(results(added)[0].path), "/sheet[2]")
        bogus = cast(BatchItem, {"command": "set", "path": "/sheet[1]/A1", "bogus": 1})
        error = raised(lambda: file.apply(bogus))
        self.assertError(error, L.PropertyError, E.CorruptBatch)
        self.assertEqual(error.item, 0)

    def test_find_and_replace_report_the_match_count(self) -> None:
        # ``find``/``replace`` props on ``set``.
        file = L.create(F.Xlsx)
        file = file.set("/sheet[1]/A1", {"value": "draft one, draft two"})
        commit = file.apply({"command": "set", "path": "/", "props": {"find": "draft", "replace": "final"}})
        self.assertEqual([outcome(result) for result in results(commit)], [(0, True, True, None, 2)])
        self.assertEqual(cell_text(commit.file, "/sheet[1]/A1"), "final one, final two")
        none = file.apply({"command": "set", "path": "/", "props": {"find": "absent", "replace": "x"}})
        self.assertEqual(results(none)[0].matched, 0)
        self.assertFalse(none.changed)
        self.assertEqual(none.file.to_bytes(), file.to_bytes())
        self.assertEqual(cell_text(file.set("/", {"find": "draft", "replace": "x"}), "/sheet[1]/A1"), "x one, x two")
        self.assertError(raised(lambda: file.set("/", {"find": "draft"})), L.PropertyError, E.MissingProperty)
        self.assertError(
            raised(lambda: file.set("/", {"find": "d", "replace": "x", "regex": True})),
            L.UnsupportedError,
            E.UnsupportedCapability,
        )

    def test_every_writable_format_batches(self) -> None:
        cases: Tuple[Tuple[File, Sequence[BatchItem]], ...] = (
            (L.create(F.Docx), [{"command": "add", "parent": "/body", "type": "paragraph", "props": {"text": "x"}}]),
            (L.create(F.Xlsx), set_items(3)),
            (L.create(F.Xlsb), set_items(3)),
            (L.create(F.Xls), set_items(3)),
            (L.create(F.Doc), [{"command": "set", "path": "/body/p[1]", "props": {"text": "x"}}]),
            (L.create(F.Rtf), [{"command": "add", "parent": "/body", "type": "paragraph", "props": {"text": "x"}}]),
            (L.open(fixture(EDITABLE_PPT)), [{"command": "set", "path": "/slide[1]/shape[3]", "props": {"text": "x"}}]),
            (L.open(fixture(SLIDESHOW_PPT)), [{"command": "swap", "path": "/slide[1]", "path2": "/slide[2]"}]),
        )
        for file, items in cases:
            with self.subTest(format=str(file.format)):
                commit = file.batch(items)
                self.assertTrue(commit.changed)
                self.assertTrue(all(result.success for result in results(commit)))
                self.assertReopens(commit.file)


# ---------------------------------------------------------------------------
# Transactions
# ---------------------------------------------------------------------------


class EditTests(WriteAssertions):
    def test_context_manager_commits(self) -> None:
        file = docx_with("A")
        before = file.to_bytes()
        with file.edit() as tx:
            self.assertIsInstance(tx, L.Edit)
            path = tx.add("/body", K.Paragraph, {"text": "B"})
            tx.set(path, {"align": "right"})
            tx.set("/body/p[1]/r[1]", {"bold": True})
            self.assertEqual(repr(tx), "<Edit: 2 staged>")
            # Reads see every operation before them.
            self.assertEqual(tx.get(path, 0)["format"]["align"], "right")
            self.assertEqual(tx.find("/body/p[9]"), None)
            self.assertEqual(len(tx.query("paragraph")), 2)
        commit = tx.commit()
        self.assertIs(tx.commit(), commit)
        self.assertEqual(repr(tx), "<Edit: committed>")
        self.assertTrue(commit.changed)
        self.assertEqual(commit.operations, 3)
        self.assertIsNone(commit.results)
        self.assertEqual(texts(commit.file, "/body")[:2], ["A", "B"])
        self.assertTrue(commit.file.get("/body/p[1]/r[1]", 0)["format"]["bold"])
        self.assertUnchanged(file, before)
        error = raised(lambda: tx.set("/body/p[1]", {"text": "late"}))
        self.assertError(error, L.PropertyError, E.InvalidArgument)

    def test_an_exception_discards(self) -> None:
        file = docx_with("A")
        tx = file.edit()
        with self.assertRaises(KeyError):
            with tx:
                tx.set("/body/p[1]", {"text": "changed"})
                raise KeyError("inside")
        self.assertEqual(repr(tx), "<Edit: discarded>")
        self.assertError(raised(tx.commit), L.PropertyError, E.InvalidArgument)
        self.assertEqual(file.text().strip(), "A")

    def test_callable_form(self) -> None:
        file = docx_with("A")
        commit = file.edit(lambda tx: tx.add("/body", K.Paragraph, {"text": "B"}))
        self.assertEqual(commit.value, Path.parse("/body/p[2]"))
        self.assertEqual(texts(commit.file, "/body")[:2], ["A", "B"])
        nothing = file.edit(lambda tx: None)
        self.assertFalse(nothing.changed)
        self.assertEqual(nothing.file.to_bytes(), file.to_bytes())

        def failing(tx: Edit) -> None:
            tx.set("/body/p[1]", {"text": "changed"})
            raise ValueError("inside")

        with self.assertRaises(ValueError):
            file.edit(failing)
        self.assertEqual(file.text().strip(), "A")

    def test_a_staged_failure_names_its_operation_and_poisons(self) -> None:
        file = L.create(F.Xlsx)
        tx = file.edit()
        tx.set("/sheet[1]/A1", {"value": 1})
        tx.set("/sheet[1]/A2", cast(Props, {"bolld": True}))
        tx.set("/sheet[1]/A3", {"value": 3})
        error = raised(tx.commit)
        self.assertError(error, L.PropertyError, E.UnsupportedProperty)
        self.assertEqual(error.item, 1)
        again = raised(lambda: tx.set("/sheet[1]/A4", {"value": 4}))
        self.assertEqual((type(again), again.code, again.item), (type(error), error.code, 1))
        self.assertEqual(repr(tx), "<Edit: failed>")
        # A failure in a later run counts the operations of earlier runs.
        tx = file.edit()
        tx.set("/sheet[1]/A1", {"value": 1})
        tx.get("/sheet[1]/A1")
        tx.set("/sheet[9]/A1", {"value": 1})
        error = raised(tx.commit)
        self.assertEqual((error.code, error.item), (E.PathNotFound, 1))

    def test_structural_operations_and_placement(self) -> None:
        file = docx_with("A", "B", "C")
        with file.edit() as tx:
            tx.swap("/body/p[1]", "/body/p[3]")
            tx.move("/body/p[1]", index=1)
            tx.remove("/body/p[3]")
        self.assertEqual(texts(tx.commit().file, "/body")[:2], ["B", "C"])
        tx = file.edit()
        self.assertError(raised(lambda: tx.move("/body/p[1]", index=0, after="/body/p[2]")), L.PropertyError, E.InvalidArgument)
        self.assertError(raised(lambda: tx.add("/body", K.Paragraph, index=-1)), L.PropertyError, E.InvalidArgument)
        self.assertError(raised(lambda: tx.set("/body/p[1]", cast(Props, 5))), L.PropertyError, E.InvalidArgument)
        # Argument errors are raised before staging: the transaction is open.
        self.assertEqual(repr(tx), "<Edit: 0 staged>")

    def test_many_sets_coalesce_into_one_commit(self) -> None:
        file = L.create(F.Xlsx)

        def fill(tx: Edit) -> None:
            for item in set_items(500):
                tx.set(item["path"], item["props"])

        commit = file.edit(fill)
        self.assertEqual(commit.operations, 500)
        self.assertEqual(commit.file.to_bytes(), file.batch(set_items(500)).file.to_bytes())

    def test_protected_files_refuse(self) -> None:
        signed = L.open(fixture(SIGNED_DOCX))
        before = signed.to_bytes()
        noop = signed.edit(lambda tx: None)
        self.assertFalse(noop.changed)
        self.assertEqual(noop.operations, 0)
        self.assertTrue(the_patch(noop).is_noop())
        self.assertEqual(noop.file.to_bytes(), before)
        self.assertTrue(noop.file.signed)
        replayed = the_patch(noop).apply(signed)
        self.assertTrue(replayed.signed)
        self.assertEqual(replayed.to_bytes(), before)

        error = raised(
            lambda: signed.edit(lambda tx: tx.set("/body/p[1]", {"text": "changed"}))
        )
        self.assertError(error, L.ProtectedError, E.DocumentProtected, SIGNED_SUGGESTION)
        for relative in LOCKED:
            with self.subTest(fixture=relative):
                error = raised(L.open(fixture(relative)).edit().commit)
                self.assertError(error, L.ProtectedError, E.DocumentProtected, PROTECTED_SUGGESTION)


# ---------------------------------------------------------------------------
# Publication and protection
# ---------------------------------------------------------------------------


class SaveTests(WriteAssertions):
    def test_xlsx_xml_attribute_limit_save_keyword(self) -> None:
        file = L.create(F.Xlsx).set("/Sheet1/A1", {"value": 1})
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "limited.xlsx")
            self.assertGreater(
                file.save_as(path, xlsx_xml_attribute_limit=250_000),
                0,
            )
            for value in (True, -1, 1 << 100):
                with self.subTest(value=value), self.assertRaises(L.PropertyError) as caught:
                    file.save_as(path, xlsx_xml_attribute_limit=value)
                self.assertIs(caught.exception.code, E.InvalidArgument)
                self.assertIn("xlsx_xml_attribute_limit", caught.exception.message)

    def test_xlsx_xml_attribute_limit_error_names_the_save_keyword(self) -> None:
        file = L.create(F.Xlsx).set("/Sheet1/A1", {"value": 1})
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "limited.xlsx")
            with self.assertRaises(L.LitchiError) as caught:
                file.save_as(path, xlsx_xml_attribute_limit=1)
            self.assertIs(caught.exception.code, E.LimitExceeded)
            self.assertIn("xlsx_xml_attribute_limit", caught.exception.suggestion or "")

    def test_save_as_and_save_round_trip_every_format(self) -> None:
        builders: Dict[str, Callable[[], File]] = {
            "docx": lambda: docx_with("saved"),
            "xlsx": lambda: L.create(F.Xlsx).set("/sheet[1]/A1", {"value": "saved"}),
            "pptx": lambda: L.create(F.Pptx),
            "xlsb": lambda: L.create(F.Xlsb).set("/sheet[1]/A1", {"value": "saved"}),
            "doc": lambda: L.create(F.Doc).set("/body/p[1]", {"text": "saved"}),
            "xls": lambda: L.create(F.Xls).set("/sheet[1]/A1", {"value": "saved"}),
            "ppt": lambda: L.create(F.Ppt),
            "rtf": lambda: L.create(F.Rtf).add("/body", K.Paragraph, {"text": "saved"})[0],
        }
        with tempfile.TemporaryDirectory() as directory:
            for name, build in builders.items():
                with self.subTest(format=name):
                    file = build()
                    path = os.path.join(directory, f"out.{name}")
                    written = file.save_as(path)
                    self.assertEqual(written, os.path.getsize(path))
                    with open(path, "rb") as handle:
                        self.assertEqual(handle.read(), file.to_bytes())
                    opened = L.open(path)
                    self.assertEqual(opened.text(), file.text())
                    # save() writes back to the path the File was opened from.
                    self.assertEqual(opened.save(), os.path.getsize(path))
                    self.assertEqual(L.open(path).text(), file.text())

    def test_save_to_the_origin_and_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "doc.docx")
            docx_with("one").save_as(path)
            opened = L.open(path)
            changed, _ = opened.add("/body", K.Paragraph, {"text": "two"})
            changed.save()
            self.assertEqual(texts(L.open(path), "/body")[:2], ["one", "two"])
            self.assertEqual(changed.save(path), os.path.getsize(path))
            error = raised(lambda: changed.save_as(path, overwrite=False))
            self.assertError(error, L.IoError, E.FileExists)
            error = raised(lambda: changed.save(os.path.join(directory, "doc.xlsx")))
            self.assertError(error, L.PropertyError, E.InvalidArgument)
            self.assertIsInstance(changed.to_bytes(), bytes)

    def test_locked_files_refuse_every_write(self) -> None:
        for relative in LOCKED:
            file = L.open(fixture(relative))
            self.assertTrue(file.locked)
            with tempfile.TemporaryDirectory() as directory:
                for call in (
                    lambda: file.set("/body/p[1]", {"text": "x"}),
                    lambda: file.add("/", K.Sheet),
                    lambda: file.remove("/sheet[1]"),
                    lambda: file.batch([]),
                    file.to_bytes,
                    lambda: file.save_as(os.path.join(directory, "out" + os.path.splitext(relative)[1])),
                ):
                    with self.subTest(fixture=relative):
                        error = raised(call)
                        self.assertError(error, L.ProtectedError, E.DocumentProtected, PROTECTED_SUGGESTION)

    def test_signed_files_keep_their_signature_until_unsigned(self) -> None:
        signed: Tuple[Tuple[str, str, Dict[PropertyKey, BatchPropValue]], ...] = (
            (SIGNED_DOCX, "/body/p[1]", {"text": "changed"}),
            (SIGNED_XLSX, "/sheet[1]/A1", {"value": "changed"}),
        )
        for relative, path, props in signed:
            with self.subTest(fixture=relative):
                file = L.open(fixture(relative))
                self.assertTrue(file.signed)
                for call in (
                    lambda: file.set(path, props),
                    lambda: file.batch([{"command": "set", "path": path, "props": props}]),
                ):
                    error = raised(call)
                    self.assertError(error, L.ProtectedError, E.DocumentProtected, SIGNED_SUGGESTION)
                # An unchanged signed file publishes with its signature.
                self.assertTrue(L.open_bytes(file.to_bytes()).signed)
                unsigned = file.unsign()
                self.assertFalse(unsigned.signed)
                self.assertTrue(file.signed)
                self.assertIs(unsigned.unsign().signed, False)
                changed = unsigned.set(path, props)
                reopened = L.open_bytes(changed.to_bytes())
                self.assertFalse(reopened.signed)
                self.assertEqual(reopened.get(path, 0).get("text"), "changed")


class ErrorClassTests(WriteAssertions):
    def test_item_attribute_pickles(self) -> None:
        error = raised(lambda: L.create(F.Xlsx).batch(set_items(2) + [{"command": "set", "path": "/sheet[9]/A1", "props": {"value": 1}}]))
        clone = pickle.loads(pickle.dumps(error))
        self.assertEqual((type(clone), clone.code, clone.item, clone.message), (type(error), error.code, 2, error.message))
        self.assertIsNone(L.LitchiError("x").item)
        self.assertEqual(L.PathError("x", item=4).item, 4)

    def test_closed_files_refuse_writes(self) -> None:
        file = docx_with("A")
        file.close()
        for call in (
            lambda: file.set("/body/p[1]", {"text": "x"}),
            lambda: file.add("/body", K.Paragraph),
            lambda: file.remove("/body/p[1]"),
            lambda: file.move("/body/p[1]"),
            lambda: file.swap("/body/p[1]", "/body/p[1]"),
            lambda: file.edit(),
            lambda: file.batch([]),
            lambda: file.apply({"command": "meta", "dumpVersion": 2}),
            file.save,
            file.to_bytes,
            file.unsign,
        ):
            error = raised(call)
            self.assertError(error, L.IoError, E.FileRequired, "open it again with litchi_py.open")
        self.assertFalse(file.signed or file.locked)


class MetadataKeywordsTests(WriteAssertions):
    """The keywords are a list: ``metadata()`` and the root
    node's ``format`` give a list of str; a set takes a list, or text split
    at ";" and ","."""

    FORMATS = (F.Docx, F.Xlsx, F.Pptx, F.Xlsb, F.Doc, F.Xls, F.Ppt, F.Odt, F.Ods, F.Odp)

    def test_list_and_text_round_trip_in_every_format(self) -> None:
        for name in self.FORMATS:
            with self.subTest(format=name):
                source = L.create(name)
                listed = source.set("/metadata", {"keywords": ["q4", "review", "a b"]})
                reopened = self.assertReopens(listed)
                self.assertEqual(metadata(reopened).get("keywords"), ["q4", "review", "a b"])
                texted = listed.set("/metadata", {"keywords": "x; y,z"})
                self.assertEqual(
                    metadata(L.open_bytes(texted.to_bytes())).get("keywords"), ["x", "y", "z"]
                )
                cleared = texted.set("/metadata", {"keywords": None})
                self.assertNotIn("keywords", L.open_bytes(cleared.to_bytes()).metadata() or {})

    def test_root_node_format_is_a_list(self) -> None:
        for name in (F.Docx, F.Xlsx, F.Pptx):
            with self.subTest(format=name):
                file = L.create(name).set("/metadata", {"keywords": ("plan", "review")})
                self.assertEqual(file.get("/", 0)["format"]["keywords"], ["plan", "review"])

    def test_a_list_holds_only_str(self) -> None:
        file = L.create(F.Docx)
        self.assertError(
            raised(lambda: file.set("/metadata", cast(Props, {"keywords": ["a", 1]}))),
            L.PropertyError,
            E.InvalidValue,
        )


if __name__ == "__main__":
    unittest.main()
