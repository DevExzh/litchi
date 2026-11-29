"""Cross-format conversion through the typed Python File API."""

from __future__ import annotations

import os
import tempfile
import unittest

import litchi_py as L

from _support import fixture


class ConversionExportTests(unittest.TestCase):
    def test_convert_to_returns_bytes_and_report(self) -> None:
        source = L.create(L.FileFormat.Docx).add(
            "/body", L.ElementKind.Paragraph, {"text": "converted"}
        )[0]
        converted = source.convert_to(L.FileFormat.Doc)
        self.assertIsInstance(converted.output, bytes)
        self.assertEqual(converted.target, L.FileFormat.Doc)
        self.assertEqual(L.open_bytes(converted.output).text().rstrip("\r\n"), source.text().rstrip("\r\n"))

    def test_export_uses_destination_extension_and_reopens(self) -> None:
        source = L.create(L.FileFormat.Docx).add(
            "/body", L.ElementKind.Paragraph, {"text": "exported"}
        )[0]
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "converted.doc")
            exported = source.export(path)
            self.assertEqual(exported.path, path)
            self.assertEqual(exported.target, L.FileFormat.Doc)
            self.assertEqual(L.open(path).text().rstrip("\r\n"), source.text().rstrip("\r\n"))

    def test_loss_fail_is_typed(self) -> None:
        source = L.create(L.FileFormat.Docx)
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(L.LitchiError):
                source.export(
                    os.path.join(directory, "converted.doc"),
                    on_loss=L.OnLoss.Fail,
                )

    def test_loss_finding_keeps_typed_category_location_and_reason(self) -> None:
        source = L.open(fixture("microsoft-office/powerpoint/powerpoint-visual-objects.pptx"))
        converted = source.convert_to(L.FileFormat.Ppt)
        self.assertTrue(converted.report.findings)
        self.assertIsInstance(converted.report.converted, dict)

        finding = next(
            finding
            for finding in converted.report.findings
            if finding.category is L.Category.Charts
        )
        self.assertIs(finding.severity, L.Severity.Dropped)
        self.assertIsInstance(finding.location, L.ConversionLocation)
        self.assertIsInstance(finding.location.kind, L.LocationKind)
        self.assertIn(
            finding.reason.kind,
            (L.ReasonKind.NotRepresentable, L.ReasonKind.NotYetSupported),
        )
        self.assertIsNone(finding.reason.limit)
        self.assertIsNone(finding.reason.source_image)


if __name__ == "__main__":
    unittest.main()
