"""CSV/TSV import and formula evaluation: ``File.import_csv``,
``File.evaluate`` and ``File.recalculate``.

Oracles: read-back through the unified read API, immutability of the input
File, the typed result records, and the cached values the producing
application stored.
"""

from __future__ import annotations

import typing
import unittest

from _support import L, fixture
from litchi_py import (
    CsvEncoding,
    ErrorCode,
    Evaluated,
    File,
    FileFormat,
    FormulaStatus,
    ImportSummary,
    RecalculatedCell,
    Recalculation,
    ValueOrigin,
)
from litchi_py.types import PathArg

WORKBOOKS = (FileFormat.Xlsx, FileFormat.Xlsb, FileFormat.Xls, FileFormat.Ods)


def cell_text(file: File, path: PathArg) -> str | None:
    return file.get(path, depth=0).get("text")


class ImportTests(unittest.TestCase):
    def test_numbers_table_and_origin_in_import_help(self) -> None:
        help_text = File.import_csv.__doc__ or ""
        self.assertIn("/sheet[1]/table[1]/B2", help_text)
        self.assertIn("fit", help_text)
        file = L.create(FileFormat.Numbers)
        commit = file.import_csv("/sheet[1]/table[1]/B2", "Item,Price\nWidget,19.99")
        self.assertEqual(cell_text(commit.file, "/sheet[1]/table[1]/C3"), "19.99")

    def test_typed_import_into_every_workbook_format(self) -> None:
        for kind in WORKBOOKS:
            with self.subTest(kind=kind):
                file = L.create(kind)
                before = file.to_bytes()
                commit = file.import_csv("/sheet[1]/B2", "name,score\nAda,36\n", header=True)
                self.assertTrue(commit.changed)
                summary = commit.value
                self.assertIsInstance(summary, ImportSummary)
                self.assertEqual((summary.row, summary.column), (1, 1))
                self.assertEqual((summary.rows, summary.columns), (2, 2))
                self.assertEqual(summary.numbers, 1)
                self.assertEqual(cell_text(commit.file, "/sheet[1]/C3"), "36")
                self.assertEqual(file.to_bytes(), before)

    def test_options_bytes_and_noop(self) -> None:
        file = L.create(FileFormat.Xlsx)
        data = "﻿a\t007\n".encode("utf-16-le")
        commit = file.import_csv("/Sheet1", data, delimiter="tab", infer=False)
        self.assertEqual(cell_text(commit.file, "/Sheet1/B1"), "007")
        explicit = file.import_csv(
            "/Sheet1", "a\t007\n".encode("utf-16-le"), delimiter="tab", encoding=CsvEncoding.Utf16Le
        )
        self.assertEqual(cell_text(explicit.file, "/Sheet1/B1"), "7")
        empty = file.import_csv("/Sheet1", b"")
        self.assertFalse(empty.changed)
        formula = file.import_csv("/Sheet1", "2,=A1*21", formulas=True)
        self.assertEqual(formula.value.formulas, 1)

    def test_errors_are_typed(self) -> None:
        file = L.create(FileFormat.Xlsx)
        # Malformed text is "invalid_input", a CorruptFileError.
        with self.assertRaises(L.CorruptFileError) as corrupt:
            file.import_csv("/Sheet1", b'"open')
        self.assertEqual(corrupt.exception.code, ErrorCode.InvalidInput)
        with self.assertRaises(L.PropertyError):
            file.import_csv("/Sheet1", "a", delimiter=";;")
        with self.assertRaises(L.PropertyError):
            file.import_csv("/Sheet1", "a", encoding=typing.cast(CsvEncoding, "utf-8"))
        with self.assertRaises(L.LitchiError) as limited:
            file.import_csv("/Sheet1", "1,2,3", max_cells=2)
        self.assertEqual(limited.exception.code, ErrorCode.LimitExceeded)
        with self.assertRaises(L.UnsupportedError):
            L.create(FileFormat.Docx).import_csv("/body", "a")


class EvaluateTests(unittest.TestCase):
    def test_evaluate_and_recalculate(self) -> None:
        file = L.create(FileFormat.Xlsx).import_csv("/Sheet1", "20,=A1+22,=A1/0", formulas=True).file
        result = file.evaluate("/Sheet1/B1")
        self.assertIsInstance(result, Evaluated)
        self.assertEqual((result.value, result.origin), (42.0, ValueOrigin.Computed))
        self.assertEqual(file.evaluate("/Sheet1/C1").value, "#DIV/0!")
        literal = file.evaluate("/Sheet1/A1")
        self.assertEqual((literal.value, literal.origin), (20.0, ValueOrigin.Literal))
        self.assertEqual(file.evaluate(L.Path.parse("Sheet1!A1")), literal)
        report = file.recalculate()
        self.assertIsInstance(report, Recalculation)
        self.assertEqual(report.uncached, 2)
        cell = report.cells[0]
        self.assertIsInstance(cell, RecalculatedCell)
        self.assertEqual((cell.sheet, cell.row, cell.column, cell.formula), (0, 0, 1, "A1+22"))
        self.assertEqual(cell.computed_value, 42.0)
        self.assertEqual(cell.status, FormulaStatus.Uncached)

    def test_cached_corpus_values_match(self) -> None:
        file = L.open(fixture("ooxml/xlsx/shared_formulas.xlsx"))
        report = file.recalculate()
        self.assertEqual(report.formulas, report.match)
        first = report.cells[0]
        self.assertEqual(first.cached_value, first.computed_value)
        self.assertEqual(first.status, FormulaStatus.Match)

    def test_unsupported_formulas_raise(self) -> None:
        file = L.create(FileFormat.Xlsx).set("/Sheet1/A1", {"formula": 'A2&"x"'})
        with self.assertRaises(L.UnsupportedError):
            file.evaluate("/Sheet1/A1")


if __name__ == "__main__":
    unittest.main()
