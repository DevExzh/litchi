"""Field refresh: ``File.refresh``.

Oracles: the typed ``RefreshSummary``, the written formula cache read back
through ``evaluate``, the exact no-op, and immutability of the refreshed
File.
"""

from __future__ import annotations

import datetime
import typing
import unittest

from _support import L
from litchi_py import (
    ElementKind,
    File,
    FileFormat,
    PageNumbers,
    RefreshField,
    RefreshStatus,
    RefreshSummary,
    ValueOrigin,
)


def workbook() -> File:
    book = L.create(FileFormat.Xlsx).set("/Sheet1/A1", {"value": 21})
    return book.set("/Sheet1/A2", {"formula": "A1*2"})


class RefreshTests(unittest.TestCase):
    def test_a_workbook_reports_then_writes_its_caches(self) -> None:
        book = workbook()
        before = book.to_bytes()
        report = book.refresh()
        self.assertFalse(report.changed)
        summary = report.value
        self.assertIsInstance(summary, RefreshSummary)
        self.assertEqual((summary.bookmarks, summary.missing_page_numbers), (0, 0))
        field = summary.fields[0]
        self.assertIsInstance(field, RefreshField)
        self.assertEqual(
            (field.type, field.path, field.status),
            ("FORMULA", "Sheet1!A2", RefreshStatus.Stale),
        )
        written = book.refresh(write_cache=True)
        self.assertTrue(written.changed)
        self.assertEqual(written.value.refreshed, 1)
        evaluated = written.file.evaluate("/Sheet1/A2")
        self.assertEqual((evaluated.value, evaluated.origin), (42.0, ValueOrigin.Cached))
        self.assertFalse(written.file.refresh(write_cache=True).changed)
        self.assertEqual(book.to_bytes(), before)

    def test_a_document_without_fields_is_unchanged(self) -> None:
        doc = L.create(FileFormat.Docx)
        doc, _ = doc.add("/body", ElementKind.Paragraph, {"text": "Plain"})
        commit = doc.refresh(clock=datetime.datetime(2026, 10, 14, 9, 30))
        self.assertFalse(commit.changed)
        self.assertEqual(commit.value.fields, [])
        self.assertFalse(doc.refresh(clock=datetime.date(2026, 10, 14)).changed)
        self.assertFalse(doc.refresh(clock="2026-10-14T09:30").changed)

    def test_a_date_that_cannot_format_is_an_argument_error(self) -> None:
        class Broken(datetime.date):
            def strftime(self, format: str) -> str:
                raise ValueError("cannot format")

        file = L.create(L.FileFormat.Docx)
        with self.assertRaises(L.PropertyError) as caught:
            file.refresh(clock=Broken(2024, 1, 2))
        self.assertIs(caught.exception.code, L.ErrorCode.InvalidArgument)

    def test_options_are_checked(self) -> None:
        doc = L.create(FileFormat.Docx)
        with self.assertRaises(L.PropertyError):
            doc.refresh(clock="2026-02-30")
        with self.assertRaises(L.PropertyError):
            doc.refresh(page_numbers=typing.cast(PageNumbers, "guess"))
        with self.assertRaises(L.PropertyError):
            doc.refresh(clock=typing.cast(str, 3))
        with self.assertRaises(L.UnsupportedError):
            L.create(FileFormat.Rtf).refresh()


if __name__ == "__main__":
    unittest.main()
