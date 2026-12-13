"""CSV/TSV import and formula evaluation: ``File.import_csv``,
``File.evaluate`` and ``File.recalculate``.

Oracles: read-back through the unified read API, immutability of the input
File, the typed result records, and the cached values the producing
application stored.
"""

from __future__ import annotations

import typing
import unittest
from decimal import Decimal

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
    def test_numbers_text_and_mixed_cell_selectors_keep_their_types(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        for data, key, literal in [
            ("10%", "text", "10%"),
            ("15pt", "value", "15pt"),
            ("1e6145", "text", "1e6145"),
            ("1,2001-01-01T00:00:00.1", "value", "1"),
            ("1,1e6145", "value", "1"),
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
            self.assertEqual(Decimal(cell_text(source, f"{table}/A1")), Decimal(expected))
            edited = source.set(f"{table}/B1", {"formula": "=A1"})
            reopened = L.open_bytes(edited.to_bytes())
            self.assertEqual(cell_text(reopened, f"{table}/B1"), "=A1")

    def test_numbers_decimal_projection_and_selector_writes(self) -> None:
        table = "/sheet[1]/table[1]"
        blank = L.create(FileFormat.Numbers)
        for a, b, relation in [
            ("9007199254740993", "9007199254740992", ">"),
            ("123456789012345.121", "123456789012345.13", "<"),
            ("1e-400", "0", ">"),
            ("1000000000000000100", "1000000000000000000", ">"),
            ("1e23", "99999999999999900000000", ">"),
        ]:
            with self.subTest(amount=a):
                source = L.open_bytes(blank.import_csv(table, f"{a},{b}").file.to_bytes())
                before = source.to_bytes()
                for address, amount in [("A1", a), ("B1", b)]:
                    cell = source.get(f"{table}/{address}", depth=0)
                    self.assertEqual(Decimal(cell["text"]), Decimal(amount))
                    actual = cell["format"]["value"]
                    if amount in {"9007199254740993", "123456789012345.121", "1e-400"}:
                        self.assertNotIsInstance(actual, float)
                        self.assertEqual(Decimal(actual), Decimal(amount))
                    else:
                        self.assertEqual(actual, float(amount))
                for key in ["value", "text"]:
                    for condition in [f"={a}", f"{relation}{b}"]:
                        selector = f"{table}/cell[{key}{condition}]"
                        self.assertEqual([n["path"] for n in source.query(selector)], [f"{table}/A1"])
                        changed = L.open_bytes(source.set(selector, {"value": "changed"}).to_bytes())
                        self.assertEqual(cell_text(changed, f"{table}/A1"), "changed")
                        self.assertEqual(cell_text(changed, f"{table}/B1"), cell_text(source, f"{table}/B1"))
                self.assertEqual(before, source.to_bytes())

    def test_numbers_ordinary_values_stay_numeric_when_copied(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        for number in (0.1, 1.23, 1.5, 123456789012345.125, 1000000000000000.25, 1e23):
            with self.subTest(number=number):
                book = L.open_bytes(blank.set(f"{table}/A1", {"value": number}).to_bytes())
                value = book.get(f"{table}/A1", 0)["format"]["value"]
                self.assertEqual(value + 1, number + 1)
                self.assertEqual(next(iter(book.query("cell")))["format"]["value"], number)
                copy = L.open_bytes(book.set(f"{table}/B1", {"value": value}).to_bytes())
                self.assertEqual(copy.get(f"{table}/B1", 0)["format"]["type"], "number")

    def test_numbers_numeric_selector_spellings_limit_mutations(self) -> None:
        blank = L.create(FileFormat.Numbers)
        table = "/sheet[1]/table[1]"
        for row, condition, target in [
            ("9007199254740993,9007199254740992", "=9,007,199,254,740,993", "A1"),
            ("9007199254740993,9007199254740992", "=9007199254740993%", "A1"),
            ("0.1,0.10000000000000001", "=0.1+", "A1"),
            ("0.1,0.10000000000000001", "=0.10000000000000001px", "B1"),
            ("1,99999999999999999999999999999999999", ">=99999999999999999999999999999999999", "B1"),
        ]:
            source = L.open_bytes(blank.import_csv(table, row).file.to_bytes())
            for key in ("value", "text"):
                selector = f"{table}/cell[{key}{condition}]"
                with self.subTest(selector=selector):
                    self.assertEqual([n["path"] for n in source.query(selector)], [f"{table}/{target}"])
                    other = f"{table}/{'A1' if target == 'B1' else 'B1'}"
                    edited = L.open_bytes(source.set(selector, {"value": "hit"}).to_bytes())
                    self.assertEqual(cell_text(edited, f"{table}/{target}"), "hit")
                    self.assertEqual(edited.get(other, 0), source.get(other, 0))

    def test_numbers_ordinary_decimals_accept_operands_and_literals(self) -> None:
        table = "/sheet[1]/table[1]"
        blank = L.create(FileFormat.Numbers)
        for amount in (
            "0.1", "0.2", "0.3", "0.3333333333333333", "2.675",
            "123.45", "1e-300", "1.7976931348623157e308", "-0.0",
        ):
            with self.subTest(amount=amount):
                csv = f"{amount},=A1,={amount},=A1*0.1"
                commit = blank.import_csv(table, csv, formulas=True)
                opened = L.open_bytes(commit.file.to_bytes())
                self.assertEqual(Decimal(cell_text(opened, f"{table}/A1")), Decimal(amount))
                self.assertTrue(opened.import_csv(table, csv, formulas=True).patch.is_noop())

    def test_numbers_formula_precision_and_cache_publication(self) -> None:
        table = "/sheet[1]/table[1]"
        blank = L.create(FileFormat.Numbers)
        before = blank.to_bytes()
        for csv in [
            "9007199254740993,9007199254740992,=A1-B1",
            "123456789012345.121,123456789012345,=A1-B1",
            "1234567890123456789012345678901234,=A1",
            "1e400,=A1",
            "1e-400,=A1",
            "=9007199254740993-9007199254740992",
            "=9007199254740993=9007199254740992",
            "=1e-400",
        ]:
            with self.subTest(csv=csv), self.assertRaises(L.UnsupportedError):
                blank.import_csv(table, csv, formulas=True)
            self.assertEqual(before, blank.to_bytes())
        for csv in ["=1000000000000000+1/4", "\n".join(f"={i}" for i in range(1, 10))]:
            commit = blank.import_csv(table, csv, formulas=True)
            reopened = L.open_bytes(commit.file.to_bytes())
            self.assertTrue(reopened.import_csv(table, csv, formulas=True).patch.is_noop())
            self.assertEqual(commit.patch.inverse().apply(reopened).to_bytes(), before)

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
