"""Known drift and bugs in the read API, and their fixes.

The oracle recorded each item as a pair of tests:

  test_<id>_..._today       asserted what the bindings did then;
  test_<id>_..._intended    asserted the fix, marked @unittest.expectedFailure.

Every item is fixed: each ``_today``
test is deleted and each ``_intended`` test is now an ordinary test. A new
item is added the same way, as a pair.

ID   Item                                                      Fix
D1   Odb detected as FileFormat.Doc; FileFormat lacks Odb      fixed
D2   Stub declares 14 of 21 formats                            fixed (stubtest)
D3   Stub declares FileFormat(Enum); runtime is no Enum        FileFormat is an Enum
D4   Raised classes contradict the stub's "Raises:" sections   LitchiError families
D5   README documents a Workbook/Worksheet API that is absent  README fixed
F10  PPTX source change raises ValueError, others Exception    IoError for all
B1   .ppt and .xls are not recognised (features not enabled)   fixed
B2   repr() panics when its preview splits a UTF-8 character   fixed
B3   DOCX Document.text() drops paragraph boundaries           File::text keeps them
B4   Run.underline() is a placeholder that returns None        fixed
B5   Handles panic when used from another thread               fixed
"""

from __future__ import annotations

import enum
import os
import subprocess
import tempfile
import typing
import unittest
from typing import Callable, List, Set, Tuple, Union

from _support import (
    CORE_FORMAT_NAMES,
    L,
    STUB_PATH,
    copy_fixture,
    fixture,
    modify_in_place,
    paragraph_texts,
    read_fixture,
    readme_api_references,
    run_isolated,
    runtime_has,
)
from litchi_py import Document, FileFormat as FF, Presentation, Run, Workbook
from litchi_py.types import FormatName

#: Anything the family openers return.
Opened = Union[Document, Presentation, Workbook]
#: A family opener: ``Document.open``, ``Presentation.open``, ``Workbook.open``.
Opener = Callable[[str], Opened]
OPENERS: Tuple[Opener, ...] = (L.Document.open, L.Presentation.open, L.Workbook.open)


class D1OdbDetectedAsDoc(unittest.TestCase):
    """``From<litchi::FileFormat>`` (src/common.rs) sent unnamed variants to
    Doc. The fix added ``FileFormat.Odb``; an unknown future format is an error."""

    ODB = (
        "libreoffice-core/dbaccess/qa/unit/data/tdf132924.odb",
        "libreoffice-core/extras/source/database/biblio.odb",
    )

    def test_d1_odb_is_reported_as_odb_intended(self) -> None:
        self.assertEqual({member.name for member in FF}, set(CORE_FORMAT_NAMES))
        for relative in self.ODB:
            self.assertEqual(L.detect_file_format(fixture(relative)), FF.Odb)
            self.assertEqual(L.detect_file_format_from_bytes(read_fixture(relative)), FF.Odb)


class D2StubListsFourteenFormats(unittest.TestCase):
    """The stub declared 14 of the 21 formats. ``FileFormat`` is now defined
    in Python (``litchi_py._enums``), so the type checkers read the runtime
    class itself, and stubtest (test_stub_sync) checks the extension's stub;
    the format vocabulary of JSON results, ``FormatName``, lists every value."""

    def test_d2_every_format_is_declared_intended(self) -> None:
        self.assertEqual(len(FF), len(CORE_FORMAT_NAMES))
        self.assertEqual(list(typing.get_args(FormatName)), [member.value for member in FF])
        stub = STUB_PATH.read_text(encoding="utf-8")
        self.assertNotIn("class FileFormat", stub, "the extension stub must not redeclare it")


class D3StubDeclaresEnum(unittest.TestCase):
    """The stub said ``class FileFormat(Enum)`` while the runtime was a plain
    pyo3 class. The fix makes the runtime class a real ``enum.Enum``, so the
    declaration and the runtime are the same class."""

    def test_d3_file_format_is_an_enum_intended(self) -> None:
        self.assertIn(enum.Enum, FF.__mro__)
        self.assertEqual(FF.__module__, "litchi_py._enums")
        self.assertIs(L.FileFormat, FF)


class D4RaisedClassesContradictStub(unittest.TestCase):
    """The stub's ``Raises:`` promised OSError for unreadable files and
    ValueError for invalid or unsupported formats, but Workbook raised a bare
    Exception for everything and the other openers for most format errors.
    The fix maps every error code to a LitchiError family whose built-in base keeps
    those promises (IoError is an OSError; UnsupportedError, CorruptFileError
    and ProtectedError are ValueErrors)."""

    def _raised(self, opener: Opener, path: str) -> Exception:
        with self.assertRaises(Exception) as caught:
            opener(path)
        return caught.exception

    def _format_error_inputs(self, directory: str) -> List[Tuple[Opener, str]]:
        plain = os.path.join(directory, "plain.txt")
        with open(plain, "wb") as handle:
            handle.write(b"not an office file\n" * 8)
        truncated = os.path.join(directory, "truncated.docx")
        docx = read_fixture("ooxml/docx/Hyperlink.docx")
        with open(truncated, "wb") as handle:
            handle.write(docx[: len(docx) // 2])
        return [
            (opener, path)
            for opener in OPENERS
            for path in (plain, truncated)
        ] + [
            (L.Document.open, fixture("ooxml/xlsx/SimpleNormal.xlsx")),
            (L.Presentation.open, fixture("ooxml/docx/Hyperlink.docx")),
            (L.Workbook.open, fixture("ooxml/pptx/sample.pptx")),
        ]

    def test_d4a_workbook_io_errors_are_oserror_intended(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            for path in (os.path.join(directory, "missing.xlsx"), directory):
                self.assertIsInstance(self._raised(L.Workbook.open, path), OSError)

    def test_d4b_format_errors_are_valueerror_intended(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            for opener, path in self._format_error_inputs(directory):
                self.assertIsInstance(self._raised(opener, path), ValueError)

    def test_d4c_workbook_unsupported_input_is_valueerror_intended(self) -> None:
        self.assertIsInstance(
            self._raised(L.Workbook.open, fixture("odf/flat/minimal-formula.fodf")), ValueError
        )


class D5ReadmeDocumentsMissingApi(unittest.TestCase):
    """README "API Reference" listed Workbook.worksheets(), worksheet_by_name()
    and Worksheet.name/row_count/column_count/cell_value/rows, none of which
    exist. The fix removed them from the README."""

    def _missing(self) -> Set[Tuple[str, str]]:
        return {ref for ref in readme_api_references() if not runtime_has(*ref)}

    def test_d5_readme_lists_only_existing_api_intended(self) -> None:
        self.assertEqual(self._missing(), set())


class F10PptxSourceChangeFlattened(unittest.TestCase):
    """F10: PPTX ``check_source()`` failures went through
    ``map_ooxml_error`` and surfaced as ValueError, other formats as a bare
    Exception. Through ``litchi::File`` every format reports ``io_error``,
    raised as IoError."""

    def _source_change_error(self, opener: Opener, relative: str) -> Exception:
        with tempfile.TemporaryDirectory() as directory:
            path = copy_fixture(relative, directory)
            handle = opener(path)
            modify_in_place(path)
            with self.assertRaises(Exception) as caught:
                handle.text()
            return caught.exception

    def test_f10_pptx_source_change_matches_other_formats_intended(self) -> None:
        pptx = self._source_change_error(L.Presentation.open, "ooxml/pptx/sample.pptx")
        docx = self._source_change_error(L.Document.open, "ooxml/docx/Hyperlink.docx")
        self.assertIs(type(pptx), type(docx))


class B1LegacyPptAndXlsNotEnabled(unittest.TestCase):
    """crates/pyo3-litchi/Cargo.toml enabled litchi's ``doc`` feature but not
    ``ppt`` or ``xls``, and OLE2 classification is gated per feature
    (crates/litchi-ops/src/detect/ole2.rs). The fix enables ``legacy``."""

    PPT = ("ole/ppt/text_shapes.ppt", "ole/ppt/SampleShow.ppt")
    XLS = ("ole/xls/Simple.xls", "ole/xls/SimpleMultiCell.xls")

    def test_b1_ppt_opens_as_presentation_intended(self) -> None:
        for relative in self.PPT:
            self.assertEqual(L.detect_file_format(fixture(relative)), FF.Ppt)
            self.assertGreaterEqual(L.Presentation.open(fixture(relative)).slide_count(), 1)

    def test_b1_xls_opens_as_workbook_intended(self) -> None:
        for relative in self.XLS:
            self.assertEqual(L.detect_file_format(fixture(relative)), FF.Xls)
            self.assertGreaterEqual(L.Workbook.open(fixture(relative)).worksheet_count(), 1)


class B2ReprPanicsOnMultibyteText(unittest.TestCase):
    """``__repr__`` previews sliced ``&text[..50]`` (Paragraph, Slide) or
    ``&text[..30]`` (Run, TableCell) by byte, which panicked when the cut fell
    inside a character (an interpreter abort in release builds). The fix cuts at
    50 or 30 characters. Still run in a subprocess, so a regression cannot
    abort the test run."""

    DRAWING = "ooxml/docx/drawing.docx"  # Russian text
    CASES = {
        "Paragraph": "document.paragraphs()[3]",  # byte 50 falls inside a letter
        "Run": "document.paragraphs()[7].runs()[2]",  # byte 30 falls inside a letter
        "TableCell": "document.tables()[1].rows()[2].cells()[0]",
    }

    def _repr_in_subprocess(self, expression: str) -> "subprocess.CompletedProcess[str]":
        code = (
            "import litchi_py\n"
            f"document = litchi_py.Document.open({fixture(self.DRAWING)!r})\n"
            f"print(repr({expression}))\n"
        )
        return run_isolated(code)

    def test_b2_repr_previews_multibyte_text_intended(self) -> None:
        for owner, expression in self.CASES.items():
            result = self._repr_in_subprocess(expression)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertTrue(result.stdout.startswith(f"<{owner}: '"), result.stdout)


class B3DocxTextDropsParagraphBoundaries(unittest.TestCase):
    """The DOCX text used ``extract_word_text``, which concatenates ``<w:t>``
    text. The fix makes ``File::text()`` (and so ``Document.text()``) join the
    paragraph texts with \\n, as the other Document formats separate
    paragraphs (DOC ends each with \\r, RTF/ODT/Pages use \\n)."""

    HYPERLINK = "ooxml/docx/Hyperlink.docx"

    def test_b3_docx_text_keeps_paragraph_boundaries_intended(self) -> None:
        document = L.Document.open(fixture(self.HYPERLINK))
        lines = document.text().splitlines()
        for text in paragraph_texts(document):
            if text:
                self.assertIn(text, lines)


class B4UnderlineIsAPlaceholder(unittest.TestCase):
    """``Run.underline`` in src/document.rs returned ``None`` unconditionally.
    The fix reads it through ``litchi::view::document::Run::underline``."""

    UNDERLINED = "libreoffice-core/sw/qa/extras/rtfimport/data/tdf108947.rtf"

    def _underlined_run(self) -> Run:
        # Paragraph 0 is "{\ul ... Sublet Agreement}" in the RTF source.
        run = L.Document.open(fixture(self.UNDERLINED)).paragraphs()[0].runs()[0]
        self.assertEqual(run.text(), "Sublet Agreement")
        return run

    def test_b4_underline_reports_underlined_text_intended(self) -> None:
        self.assertIs(self._underlined_run().underline(), True)


class B5HandlesPanicAcrossThreads(unittest.TestCase):
    """Every handle class was ``#[pyclass(unsendable)]``, so pyo3 panicked when
    one was used from a thread other than its creator. The fix makes the classes
    ``frozen`` and thread-safe over the ``Send + Sync`` ``litchi::File``.
    Subprocess for the same reason as B2."""

    CODE = (
        "import sys, threading, litchi_py\n"
        "document = litchi_py.Document.open({path!r})\n"
        "result = {{}}\n"
        "def read():\n"
        "    try:\n"
        "        result['text'] = document.text()\n"
        "    except BaseException as error:\n"
        "        result['error'] = error\n"
        "worker = threading.Thread(target=read)\n"
        "worker.start()\n"
        "worker.join()\n"
        "if 'error' in result:\n"
        "    print(type(result['error']).__name__, result['error'], file=sys.stderr)\n"
        "    sys.exit(3)\n"
        "print(result['text'])\n"
    )

    def _cross_thread_read(self) -> "subprocess.CompletedProcess[str]":
        return run_isolated(self.CODE.format(path=fixture("ooxml/docx/Hyperlink.docx")))

    def test_b5_cross_thread_read_succeeds_intended(self) -> None:
        result = self._cross_thread_read()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("Following is a hyperlink.", result.stdout)


if __name__ == "__main__":
    unittest.main()
