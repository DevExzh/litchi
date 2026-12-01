# pyright: reportPrivateUsage=false
# The family table is checked through the private error_class on purpose.
"""The ``LitchiError`` exception hierarchy.

Every error the bindings raise for a file is a ``LitchiError`` carrying the
unified error's ``code``, ``message`` and ``suggestion``. Each family class
also derives from the built-in exception the oracle contract pins, so
``except OSError`` and ``except ValueError`` keep working. The editing API
relies on these class names.
"""

from __future__ import annotations

import copy
import os
import pickle
import tempfile
import unittest
from typing import Dict, Optional, Tuple, Type, Union

from _support import L, copy_fixture, fixture, modify_in_place, read_fixture
from litchi_py import Document, ErrorCode, LitchiError, Presentation, Workbook, _errors

Opener = Union[Type[Document], Type[Presentation], Type[Workbook]]
OPENERS: Tuple[Opener, ...] = (L.Document, L.Presentation, L.Workbook)

FAMILIES: Dict[str, Type[Exception]] = {
    "PathError": LookupError,
    "PropertyError": ValueError,
    "UnsupportedError": ValueError,
    "IoError": OSError,
    "CorruptFileError": ValueError,
    "ProtectedError": ValueError,
}

DEFAULT_CODES: Dict[str, ErrorCode] = {
    "LitchiError": ErrorCode.InternalError,
    "PathError": ErrorCode.PathNotFound,
    "PropertyError": ErrorCode.InvalidValue,
    "UnsupportedError": ErrorCode.UnsupportedCapability,
    "IoError": ErrorCode.IoError,
    "CorruptFileError": ErrorCode.CorruptFile,
    "ProtectedError": ErrorCode.DocumentProtected,
}


#: Python suggestions of an edit of a read-only legacy file.
CONVERT_TO_DOCX = (
    "convert the document to DOCX with File.export or File.convert_to(FileFormat.Docx) and edit the copy"
)
CONVERT_TO_XLSX = (
    "convert the workbook to XLSX with File.export or File.convert_to(FileFormat.Xlsx) and edit the copy"
)
CONVERT_TO_PPTX = (
    "convert the presentation to PPTX with File.export or File.convert_to(FileFormat.Pptx) and edit the copy"
)


def family(name: str) -> Type[LitchiError]:
    """The exception class ``litchi_py`` exports as ``name``."""
    cls: object = getattr(L, name)
    assert isinstance(cls, type) and issubclass(cls, LitchiError)
    return cls


def raised(opener: Opener, path: str) -> LitchiError:
    try:
        opener.open(path)
    except LitchiError as error:
        return error
    raise AssertionError(f"{opener.__name__}.open({path!r}) did not raise")


class HierarchyTests(unittest.TestCase):
    def test_base_class(self) -> None:
        self.assertIn(Exception, L.LitchiError.__mro__)
        # Defined in litchi_py._errors and published by the package.
        self.assertEqual(L.LitchiError.__module__, "litchi_py._errors")
        self.assertIs(L.LitchiError, family("LitchiError"))
        for name in ("code", "message", "suggestion", "item"):
            self.assertIsInstance(getattr(L.LitchiError, name), property)

    def test_family_classes(self) -> None:
        for name, builtin in FAMILIES.items():
            with self.subTest(cls=name):
                cls = family(name)
                self.assertIn(L.LitchiError, cls.__mro__)
                self.assertTrue(issubclass(cls, builtin))
                self.assertEqual(cls.__module__, "litchi_py._errors")

    def test_families_do_not_overlap_the_other_builtins(self) -> None:
        self.assertFalse(issubclass(L.IoError, ValueError))
        self.assertFalse(issubclass(L.LitchiError, (OSError, ValueError, LookupError)))
        self.assertFalse(issubclass(L.PathError, ValueError))
        for name in ("PropertyError", "UnsupportedError", "CorruptFileError", "ProtectedError"):
            self.assertFalse(issubclass(family(name), (OSError, LookupError)), name)

    def test_construction(self) -> None:
        for name, code in DEFAULT_CODES.items():
            with self.subTest(cls=name):
                cls = family(name)
                self.assertIs(cls.default_code, code)
                error = cls("went wrong")
                self.assertIs(error.code, code)
                self.assertIsNone(error.item)
                self.assertEqual(error.message, "went wrong")
                self.assertIsNone(error.suggestion)
                self.assertEqual(str(error), "went wrong")
                self.assertEqual(error.args, ("went wrong",))
        error = L.IoError("cannot read", ErrorCode.FileNotFound, "check the path", 3)
        self.assertEqual(
            (error.code, error.message, error.suggestion, error.item),
            (ErrorCode.FileNotFound, "cannot read", "check the path", 3),
        )
        self.assertEqual(error.code.value, "file_not_found")
        self.assertEqual(str(error), "cannot read (suggestion: check the path)")
        self.assertIsNone(error.errno)
        keyword = L.UnsupportedError(
            message="m", code=ErrorCode.UnsupportedFormat, suggestion="s"
        )
        self.assertEqual((keyword.code, keyword.suggestion), (ErrorCode.UnsupportedFormat, "s"))

    def test_error_class_maps_every_code_to_its_family(self) -> None:
        error_class = _errors.error_class
        for code in ErrorCode:
            with self.subTest(code=code):
                cls = error_class(code)
                self.assertIn(L.LitchiError, cls.__mro__)
                if cls is not L.LitchiError:
                    self.assertIn(cls.__name__, FAMILIES)
        self.assertIs(error_class(ErrorCode.InvalidXpath), L.PathError)
        self.assertIs(error_class(ErrorCode.CorruptBatch), L.PropertyError)
        self.assertIs(error_class(ErrorCode.InvalidInput), L.CorruptFileError)
        self.assertIs(error_class(ErrorCode.LimitExceeded), L.LitchiError)

    def test_attributes_are_read_only(self) -> None:
        error = L.LitchiError("m", ErrorCode.InternalError)
        for name in ("code", "message", "suggestion", "item"):
            with self.assertRaises(AttributeError):
                setattr(error, name, "x")

    def test_pickle_and_copy_round_trip(self) -> None:
        errors: Tuple[LitchiError, ...] = (
            L.IoError("cannot read", ErrorCode.FileNotFound, "check the path"),
            L.UnsupportedError("detected Docx", ErrorCode.UnsupportedFormat, None, 2),
            raised(L.Presentation, fixture("ooxml/docx/Hyperlink.docx")),
        )
        for error in errors:
            unpickled: object = pickle.loads(pickle.dumps(error))
            assert isinstance(unpickled, LitchiError)
            for clone in (unpickled, copy.copy(error)):
                with self.subTest(error=repr(error)):
                    self.assertIs(type(clone), type(error))
                    self.assertEqual(
                        (clone.code, clone.message, clone.suggestion, clone.item, str(clone)),
                        (error.code, error.message, error.suggestion, error.item, str(error)),
                    )


class RaisedErrorTests(unittest.TestCase):
    """The class, code and suggestion of each kind of open and read failure."""

    def assertError(
        self,
        error: LitchiError,
        cls: Type[LitchiError],
        code: ErrorCode,
        suggestion: Optional[str] = None,
    ) -> None:
        self.assertIs(type(error), cls, repr(error))
        self.assertIs(error.code, code)
        self.assertEqual(error.suggestion, suggestion)
        expected = error.message
        if suggestion is not None:
            expected += f" (suggestion: {suggestion})"
        self.assertEqual(str(error), expected)

    def test_unreadable_paths(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            missing = os.path.join(directory, "missing.docx")
            for opener in OPENERS:
                with self.subTest(opener=opener.__name__):
                    self.assertError(raised(opener, missing), L.IoError, ErrorCode.FileNotFound)
                    self.assertError(raised(opener, directory), L.IoError, ErrorCode.IoError)

    def test_inputs_that_are_not_office_files(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            plain = os.path.join(directory, "notes.txt")
            with open(plain, "wb") as handle:
                handle.write(b"plain text, not an office file\n" * 8)
            truncated = os.path.join(directory, "truncated.docx")
            docx = read_fixture("ooxml/docx/Hyperlink.docx")
            with open(truncated, "wb") as handle:
                handle.write(docx[: len(docx) // 2])
            for opener in OPENERS:
                with self.subTest(opener=opener.__name__):
                    error = raised(opener, plain)
                    self.assertError(error, L.UnsupportedError, ErrorCode.UnsupportedFormat)
                    self.assertEqual(error.message, "not a recognized Office file")
                    self.assertError(raised(opener, truncated), L.CorruptFileError, ErrorCode.CorruptFile)

    def test_wrong_opener_names_the_right_one(self) -> None:
        cases: Tuple[Tuple[Opener, str, str, str], ...] = (
            (L.Presentation, "ooxml/docx/Hyperlink.docx", "Docx", "Document.open"),
            (L.Workbook, "iwork/pages/basic.pages", "Pages", "Document.open"),
            (L.Document, "ole/ppt/SampleShow.ppt", "Ppt", "Presentation.open"),
            (L.Workbook, "iwork/keynote/basic.key", "Keynote", "Presentation.open"),
            (L.Document, "ole/xls/Simple.xls", "Xls", "Workbook.open"),
            (L.Presentation, "iwork/numbers/basic.numbers", "Numbers", "Workbook.open"),
        )
        for opener, relative, detected, right in cases:
            with self.subTest(opener=opener.__name__, fixture=relative):
                error = raised(opener, fixture(relative))
                self.assertError(
                    error, L.UnsupportedError, ErrorCode.UnsupportedFormat, f"open it with {right}"
                )
                self.assertEqual(
                    error.message, f"detected {detected}, which this operation does not handle"
                )

    def test_formats_no_opener_reads_get_no_suggestion(self) -> None:
        # Odg is detected, but no family opener reads OpenDocument drawings
        # (litchi_py.open holds them as File).
        for opener in OPENERS:
            with self.subTest(opener=opener.__name__):
                error = raised(opener, fixture("libreoffice-core/desktop/qa/data/BlankDrawDocument.odg"))
                self.assertError(error, L.UnsupportedError, ErrorCode.UnsupportedFormat)
                self.assertIsNone(error.suggestion)

    def test_word2_compound_file_is_unsupported(self) -> None:
        # A compound file whose FIB names Word for Windows 2.0, whose files
        # carry nFib 45 (0x002D): the Word 6.0 fixture with its nFib
        # rewritten in place.
        data = bytearray(read_fixture("ole/doc/word6-no-table-stream.doc"))
        fib = data.find(b"\xdc\xa5\x65\x00")
        self.assertGreaterEqual(fib, 0)
        data[fib + 2 : fib + 4] = b"\x2d\x00"
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "word2.doc")
            with open(path, "wb") as handle:
                handle.write(bytes(data))
            error = raised(L.Document, path)
        self.assertError(error, L.UnsupportedError, ErrorCode.UnsupportedFormat)
        self.assertIn("Word 2.0", error.message)

    def test_unsupported_variants(self) -> None:
        for opener in OPENERS:
            with self.subTest(opener=opener.__name__):
                self.assertError(
                    raised(opener, fixture("odf/flat/minimal-formula.fodf")),
                    L.UnsupportedError,
                    ErrorCode.UnsupportedCapability,
                )

    def test_word6_edits_are_read_only(self) -> None:
        file = L.open(fixture("ole/doc/word6-no-table-stream.doc"))
        try:
            file.set("/body/p[1]", {"text": "changed"})
        except LitchiError as error:
            self.assertIs(type(error), L.UnsupportedError)
            self.assertIs(error.code, ErrorCode.UnsupportedCapability)
            self.assertIn("read-only", error.message)
            self.assertEqual(error.suggestion, CONVERT_TO_DOCX)
        else:
            raise AssertionError("editing a Word 6.0 document did not raise")
        # The untouched source still saves byte for byte.
        self.assertEqual(file.to_bytes(), read_fixture("ole/doc/word6-no-table-stream.doc"))

    def test_word2_documents_read_and_edits_are_read_only(self) -> None:
        # A Word for Windows 2.0 file is not a compound file; it still opens
        # as a document.
        file = L.open(fixture("govdocs1/doc/883207.doc"))
        self.assertIn("ELECTRICAL SPECIFICATION", file.text())
        try:
            file.set("/body/p[3]", {"text": "changed"})
        except LitchiError as error:
            self.assertIs(type(error), L.UnsupportedError)
            self.assertIs(error.code, ErrorCode.UnsupportedCapability)
            self.assertIn("Word for Windows 2.0", error.message)
            self.assertIn("read-only", error.message)
            self.assertEqual(error.suggestion, CONVERT_TO_DOCX)
        else:
            raise AssertionError("editing a Word 2.0 document did not raise")
        self.assertEqual(file.to_bytes(), read_fixture("govdocs1/doc/883207.doc"))

    def test_read_only_refusals_name_the_python_conversion(self) -> None:
        cases: Tuple[Tuple[str, str, str], ...] = (
            ("govdocs1/xls/107188.xls", "/Sheet1/A1", CONVERT_TO_XLSX),
            ("govdocs1/xls/600796.xls", "/Sheet1/A1", CONVERT_TO_XLSX),
            ("govdocs1/ppt/312138.ppt", "/slide[1]", CONVERT_TO_PPTX),
        )
        for relative, path, suggestion in cases:
            with self.subTest(fixture=relative):
                file = L.open(fixture(relative))
                try:
                    file.set(path, {"text": "changed"})
                except LitchiError as error:
                    self.assertIs(error.code, ErrorCode.UnsupportedCapability)
                    self.assertIn("read-only", error.message)
                    self.assertEqual(error.suggestion, suggestion)
                else:
                    raise AssertionError(f"editing {relative} did not raise")

    def test_conversion_suggestions_name_python_api(self) -> None:
        # Every name the suggestion uses exists in litchi_py.
        for suggestion in (CONVERT_TO_DOCX, CONVERT_TO_XLSX, CONVERT_TO_PPTX):
            self.assertNotIn("::", suggestion)
        self.assertTrue(callable(L.File.export) and callable(L.File.convert_to))
        for member in ("Docx", "Xlsx", "Pptx"):
            self.assertIsInstance(getattr(L.FileFormat, member), L.FileFormat)

    def test_a_fixed_limit_keeps_its_suggestion(self) -> None:
        # The 64 KiB bound of an RTF information text is fixed in the
        # reader: no option raises it, so its advice reaches Python.
        file = L.open(fixture("rtf/testUnicode.rtf"))
        try:
            file.set("/metadata", {"title": "x" * (64 * 1024 + 1)})
        except LitchiError as error:
            self.assertIs(error.code, ErrorCode.LimitExceeded)
            self.assertEqual(
                error.suggestion,
                "shorten the value to at most 64 KiB, the most an RTF reader decodes as one text run",
            )
        else:
            raise AssertionError("a 64 KiB title did not raise")

    def test_a_limit_only_a_rust_option_raises_has_no_suggestion(self) -> None:
        # Rust raises the batch item bound with `batch::SourceLimits`, which
        # litchi_py does not take: its default stands, so there is no advice.
        file = L.create(L.FileFormat.Docx)
        items = ",".join(['{"command":"get","path":"/"}'] * 100_001)
        try:
            file.batch(f"[{items}]")
        except LitchiError as error:
            self.assertIs(error.code, ErrorCode.LimitExceeded)
            self.assertIsNone(error.suggestion)
        else:
            raise AssertionError("a batch past the item bound did not raise")

    def test_a_conversion_limit_names_its_keyword(self) -> None:
        file = L.open(fixture("ooxml/docx/Hyperlink.docx"))
        for keyword, suggestion in (
            ("max_output_bytes", "raise max_output_bytes if the output size is acceptable"),
            ("max_input_bytes", "raise max_input_bytes if the input is trusted"),
        ):
            with self.subTest(keyword=keyword):
                try:
                    if keyword == "max_output_bytes":
                        file.convert_to(L.FileFormat.Doc, max_output_bytes=16)
                    else:
                        file.convert_to(L.FileFormat.Doc, max_input_bytes=16)
                except LitchiError as error:
                    self.assertIs(error.code, ErrorCode.LimitExceeded)
                    self.assertEqual(error.suggestion, suggestion)
                else:
                    raise AssertionError(f"{keyword}=16 did not raise")

    def test_encrypted_document(self) -> None:
        error = raised(L.Document, fixture("ole/doc/PasswordProtected.doc"))
        self.assertIs(type(error), L.ProtectedError)
        self.assertIs(error.code, ErrorCode.DocumentProtected)
        self.assertEqual(error.message, "the Doc document is encrypted")
        self.assertIn("password", error.suggestion or "")
        # The encrypted .doc is still a Doc: another opener names it.
        self.assertError(
            raised(L.Workbook, fixture("ole/doc/PasswordProtected.doc")),
            L.UnsupportedError,
            ErrorCode.UnsupportedFormat,
            "open it with Document.open",
        )
        # Legacy encryption of the other formats opens as File::Locked too,
        # among them PowerPoint's RC4 CryptoAPI, which a build without the
        # `encryption` feature cannot decrypt (before, it was an
        # UnsupportedError).
        encrypted: Tuple[Tuple[Opener, str, str], ...] = (
            (L.Workbook, "ole/xls/password.xls", "Xls"),
            (L.Workbook, "poi/test-data/spreadsheet/xor-encryption-abc.xls", "Xls"),
            (L.Document, "poi/test-data/document/password_password_cryptoapi.doc", "Doc"),
            (L.Presentation, "poi/test-data/slideshow/Password_Protected-hello.ppt", "Ppt"),
        )
        for opener, relative, name in encrypted:
            with self.subTest(fixture=relative):
                error = raised(opener, fixture(relative))
                self.assertIs(type(error), L.ProtectedError)
                self.assertEqual(error.message, f"the {name} document is encrypted")

    def test_source_change_is_one_io_error_for_every_format(self) -> None:
        cases: Tuple[Tuple[Opener, str], ...] = (
            (L.Document, "ooxml/docx/Hyperlink.docx"),
            (L.Presentation, "ooxml/pptx/sample.pptx"),
            (L.Workbook, "ooxml/xlsx/SimpleNormal.xlsx"),
            (L.Workbook, "ooxml/xlsb/Simple.xlsb"),
            (L.Document, "odf/corpus/writer-table.odt"),
            (L.Workbook, "odf/corpus/calc-two-sheets.ods"),
            (L.Presentation, "odf/odp/tdf169979.odp"),
        )
        for opener, relative in cases:
            with self.subTest(fixture=relative), tempfile.TemporaryDirectory() as directory:
                path = copy_fixture(relative, directory)
                handle = opener.open(path)
                modify_in_place(path)
                with self.assertRaises(L.IoError) as caught:
                    handle.text()
                self.assertError(caught.exception, L.IoError, ErrorCode.IoError)
                self.assertIn("source changed", caught.exception.message)

    def test_except_clauses(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            missing = os.path.join(directory, "missing.xlsx")
            classes: Tuple[Type[Exception], ...] = (OSError, L.IoError, L.LitchiError, Exception)
            for cls in classes:
                with self.assertRaises(cls):
                    L.Workbook.open(missing)
        wrong = fixture("ooxml/pptx/sample.pptx")
        format_classes: Tuple[Type[Exception], ...] = (
            ValueError,
            L.UnsupportedError,
            L.LitchiError,
        )
        for cls in format_classes:
            with self.assertRaises(cls):
                L.Workbook.open(wrong)
        try:
            L.Workbook.open(wrong)
        except OSError:  # pragma: no cover - must not match
            self.fail("a format error must not be an OSError")
        except ValueError:
            pass


if __name__ == "__main__":
    unittest.main()
