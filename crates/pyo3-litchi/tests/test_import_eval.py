"""CSV/TSV import and formula evaluation: ``File.import_csv``,
``File.evaluate`` and ``File.recalculate``.

Oracles: read-back through the unified read API, immutability of the input
File, the typed result records, and the cached values the producing
application stored.
"""

from __future__ import annotations

import os
import typing
import unittest
from decimal import Decimal
from pathlib import Path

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
from litchi_py.types import PathArg, Props

WORKBOOKS = (FileFormat.Xlsx, FileFormat.Xlsb, FileFormat.Xls, FileFormat.Ods)


def cell_text(file: File, path: PathArg) -> str | None:
    return file.get(path, depth=0).get("text")


class ImportTests(unittest.TestCase):
    def test_numbers_text_and_mixed_cell_selectors_keep_their_types(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        for data, key, literal in [
            ("10%", "text", "10%"),
            ("15pt", "value", "15pt"),
            ("1,2001-01-01T00:00:00.1", "value", "1"),
            ("1,99999999999999999999999999999999999t", "value", "1"),
        ]:
            with self.subTest(data=data):
                source = L.open_bytes(blank.import_csv(table, data).file.to_bytes())
                selector = f"{table}/cell[{key}={literal}]"
                self.assertEqual([n["path"] for n in source.query(selector)], [f"{table}/A1"])
                edited = L.open_bytes(source.set(selector, {"value": "changed"}).to_bytes())
                self.assertEqual(cell_text(edited, f"{table}/A1"), "changed")
                if "," in data:
                    self.assertEqual(edited.get(f"{table}/B1", 0), source.get(f"{table}/B1", 0))

    def test_numbers_float_ties_remain_valid_formula_inputs(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        for number, expected in [
            (123456789012345.125, "123456789012345.13"),
            (1000000000000000.25, "1000000000000000.3"),
        ]:
            cell = blank.set(f"{table}/A1", {"value": number})
            source = L.open_bytes(cell.to_bytes())
            text = cell_text(source, f"{table}/A1")
            assert text is not None
            self.assertEqual(Decimal(text), Decimal(expected))
            edited = source.set(f"{table}/B1", {"formula": "=A1"})
            reopened = L.open_bytes(edited.to_bytes())
            self.assertEqual(cell_text(reopened, f"{table}/B1"), "=A1")

    def test_numbers_ordinary_values_stay_numeric_when_copied(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        for number in (0.1, 1.23, 1.5, 123456789012345.125, 1000000000000000.25, 1e23):
            with self.subTest(number=number):
                book = L.open_bytes(blank.set(f"{table}/A1", {"value": number}).to_bytes())
                value = book.get(f"{table}/A1", 0)["format"]["value"]
                assert isinstance(value, (int, float))
                self.assertEqual(value + 1, number + 1)
                self.assertEqual(next(iter(book.query("cell")))["format"]["value"], number)
                copy = L.open_bytes(book.set(f"{table}/B1", {"value": value}).to_bytes())
                self.assertEqual(copy.get(f"{table}/B1", 0)["format"]["type"], "number")

    def test_numbers_native_selectors_and_zero_replacements(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        path = f"{table}/A1"
        for x, test, code in [
            (0.1, "value!=0.10000000000000001", ErrorCode.ZeroMatches),
            (1.0, "value<1e400", ErrorCode.InvalidSelector),
            (-0.0, "text<1e-400", ErrorCode.ZeroMatches),
        ]:
            book = L.open_bytes(blank.set(path, {"value": x}).to_bytes())
            selector = f"{table}/cell[{test}]"
            self.assertEqual(list(book.query(selector)), [])
            with self.assertRaises(L.LitchiError) as raised:
                book.set(selector, {"value": "hit"})
            self.assertEqual(raised.exception.code, code)
        for dependent in (False, True):
            source = blank.set(path, {"value": -0.0})
            if dependent:
                formula: Props = {"formula": "=A1"}
                source = source.set(f"{table}/B1", formula)
            before = source.to_bytes()
            changed = L.open_bytes(before).set(path, {"value": 0})
            self.assertEqual(cell_text(changed, path), "-0")
            self.assertEqual(changed.to_bytes(), before)

    def test_numbers_mixed_native_values_keep_exact_decimal_selectors(self) -> None:
        table = "/sheet[1]/table[1]"
        blank = L.create(FileFormat.Numbers)
        root = os.environ.get("LITCHI_NUMBERS_LEGACY")
        for index, (token, neighbor) in enumerate([
            ("0.3", "0.30000000000000004"), ("0.35", "0.35000000000000003"),
            ("0.7", "0.7000000000000001"), ("2.675", "2.6750000000000003"),
            ("19.99", "19.990000000000002"),
        ]):
            with self.subTest(number=token):
                imported = blank.import_csv(table, f"{token},=1+1", formulas=True)
                data = imported.file.to_bytes()
                if root:
                    original = (Path(root) / f"mixed-{index}.numbers").read_bytes()
                    self.assertEqual(data, original)
                    data = original
                source = L.open_bytes(data)
                cell = source.get(f"{table}/A1", 0)
                self.assertEqual(cell["format"]["value"], float(token))
                self.assertEqual(cell.get("text"), token)
                self.assertEqual(next(iter(source.query("cell"))).get("text"), token)
                matches = source.query(f"{table}/cell[value={token}]")
                self.assertEqual([n["path"] for n in matches], [f"{table}/A1"])
                self.assertEqual(list(source.query(f"{table}/cell[value={neighbor}]")), [])

    def test_numbers_csv_refuses_rounding_and_supports_explicit_text(self) -> None:
        table = "/sheet[1]/table[1]"
        blank = L.create(FileFormat.Numbers)
        before = blank.to_bytes()
        for token in [
            "9007199254740993", "123456789012345.121", "1234567890123456789012345678901234",
            "1e400", "1e-400", "-1e-400", "0.10000000000000001", "1e6145",
        ]:
            for csv in [f"{token},1", f"1,=A1+{token}"]:
                with self.subTest(csv=csv), self.assertRaises(L.LitchiError) as caught:
                    blank.import_csv(table, csv, formulas=True)
                self.assertEqual(caught.exception.code, ErrorCode.InvalidValue)
                self.assertEqual(before, blank.to_bytes())
            data = blank.import_csv(table, token, infer=False).file.to_bytes()
            source = L.open_bytes(data)
            self.assertEqual(cell_text(source, f"{table}/A1"), token)
            self.assertEqual(source.get(f"{table}/A1", 0)["format"]["type"], "text")
        for csv in ["=1000000000000000+1/4", "\n".join(f"={i}" for i in range(1, 10))]:
            commit = blank.import_csv(table, csv, formulas=True)
            reopened = L.open_bytes(commit.file.to_bytes())
            repeat = reopened.import_csv(table, csv, formulas=True).patch
            assert repeat is not None and commit.patch is not None
            self.assertTrue(repeat.is_noop())
            self.assertEqual(commit.patch.inverse().apply(reopened).to_bytes(), before)

    def test_numbers_table_and_origin_in_import_help(self) -> None:
        help_text = File.import_csv.__doc__ or ""
        self.assertIn("/sheet[1]/table[1]/B2", help_text)
        self.assertIn("fit", help_text)
        file = L.create(FileFormat.Numbers)
        commit = file.import_csv("/sheet[1]/table[1]/B2", "Item,Price\nWidget,19.5")
        self.assertEqual(cell_text(commit.file, "/sheet[1]/table[1]/C3"), "19.5")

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
