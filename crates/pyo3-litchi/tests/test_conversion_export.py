"""Cross-format conversion through the typed Python File API."""

from __future__ import annotations

import os
import tempfile
import unittest
from typing import Callable

import litchi_py as L

from _support import fixture


class ConversionExportTests(unittest.TestCase):
    def test_xlsb_rule_losses_keep_source_object_coordinates(self) -> None:
        source = L.open(fixture("biff8/crossed-rule-ranges.xls"))
        findings = source.convert_to("xlsb").report.findings
        rules = [f for f in findings if f.category is L.Category.ConditionalFormatting]
        self.assertEqual(
            [(f.location.sheet, f.location.index) for f in rules],
            [(0, 0), (0, 1)],
        )
        (validation,) = (f for f in findings if f.category is L.Category.DataValidation)
        self.assertIs(validation.reason.kind, L.ReasonKind.XlsbValidationOrigin)
        self.assertEqual((validation.location.sheet, validation.location.index), (0, 0))
        for finding in [*rules, validation]:
            self.assertIs(finding.location.kind, L.LocationKind.SheetObject)
            self.assertIsNone(finding.location.detail)
            self.assertIsNone(finding.reason.detail)

    def test_xlsb_pivot_loss_preserves_the_source_range_and_explanation(self) -> None:
        source = L.open(fixture("microsoft-office/excel/excel-pivot-controls.xls"))
        findings = source.convert_to("xlsb").report.findings
        (pivot,) = (f for f in findings if f.category is L.Category.Pivots)
        self.assertIs(pivot.reason.kind, L.ReasonKind.PivotTable)
        self.assertIn("without a live PivotTable", pivot.reason.detail or "")
        self.assertIs(pivot.location.kind, L.LocationKind.Range)
        self.assertEqual((pivot.location.sheet, pivot.location.first_row, pivot.location.last_row), (1, 2, 5))
        self.assertIsNone(pivot.reason.cache_index)
        self.assertIsNone(pivot.reason.count)

    def test_excel_export_to_ods_keeps_formulas_and_reports_losses(self) -> None:
        source = L.open(fixture("microsoft-office/excel/excel-values-formulas-chart.xlsx"))
        converted = source.convert_to("ods")
        self.assertIs(converted.target, L.FileFormat.Ods)
        self.assertTrue(converted.report.findings)
        reopened = L.open_bytes(converted.output)
        self.assertEqual(reopened.get("/sheet[2]/A1").get("text"), "Item")
        self.assertEqual(reopened.get("/sheet[2]/D2")["format"]["formula"], "of:=[.B2]*[.C2]")
        with self.assertRaises(L.LitchiError):
            source.convert_to(L.FileFormat.Ods, on_loss=L.OnLoss.Fail)

    def test_rtf_and_odt_conversion_preserves_unicode(self) -> None:
        source = L.open_bytes(br"{\rtf1\ansi from RTF \u937?}")
        odt = source.convert_to(L.FileFormat.Odt)
        self.assertIs(odt.target, L.FileFormat.Odt)
        document = L.open_bytes(odt.output)
        rtf = document.convert_to("rtf")
        self.assertIs(rtf.target, L.FileFormat.Rtf)
        self.assertEqual(document.convert_to(".RTF").output, rtf.output)
        self.assertIn("from RTF Ω", L.open_bytes(rtf.output).text())
        with self.assertRaises(L.PropertyError) as caught:
            document.convert_to("unknown-format")
        self.assertIs(caught.exception.code, L.ErrorCode.InvalidArgument)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "result.rtf")
            document.export(path)
            self.assertIn("from RTF Ω", L.open(path).text())

    def test_word_rendering_uncertainty_is_typed(self) -> None:
        source = L.open_bytes(br"{\rtf1\ansi \pagebb0 One\par Two}")
        for target in (L.FileFormat.Doc, L.FileFormat.Docx):
            findings = source.convert_to(target).report.findings
            self.assertIn(L.ReasonKind.UnverifiedRendering, [f.reason.kind for f in findings])
            with self.assertRaises(L.LitchiError):
                source.convert_to(target, on_loss=L.OnLoss.Fail, verify_output=False)

    def test_strict_word_readback_checks_section_defaults(self) -> None:
        source = L.open_bytes(br"{\rtf1\ansi \gutter720\sectd Invoice}")
        for target in (L.FileFormat.Doc, L.FileFormat.Docx):
            self.assertFalse(source.convert_to(target).report.findings)
            with self.assertRaisesRegex(L.LitchiError, "OutputNotEquivalent"):
                source.convert_to(target, on_loss=L.OnLoss.Fail, verify_output=False)

    def test_strict_word_source_default_names_the_unresolved_property(self) -> None:
        source = L.open_bytes(br"{\rtf1\ansi{\fonttbl{\f0\fnil\fcharset128 Arial Unicode MS;}}"
                              br"{\f0\lang1033 \u26085?\u26412?}\par}")
        self.assertFalse(source.convert_to("docx").report.findings)
        with self.assertRaisesRegex(L.LitchiError, "ImplicitEastAsianSize"):
            source.convert_to("docx", on_loss=L.OnLoss.Fail, verify_output=False)

    def test_strict_word_unterminated_colour_entry(self) -> None:
        source = L.open_bytes(br"{\rtf1\ansi {\colortbl;\red255\green0\blue0}Alpha {\cf1 beta} gamma}")
        for target in ("docx", "doc"):
            self.assertFalse(source.convert_to(target).report.findings)
            with self.assertRaisesRegex(L.LitchiError, "UnterminatedColorEntry"):
                source.convert_to(target, on_loss=L.OnLoss.Fail, verify_output=False)

    def test_rtf_unicode_fallback_visibility(self) -> None:
        source = L.open_bytes(br"{\rtf1\ansi {\uc1 A\u233\v HiddenText}Visible}")
        for target in (L.FileFormat.Doc, L.FileFormat.Docx):
            result = source.convert_to(target)
            self.assertIn(L.ReasonKind.AmbiguousUnicodeFallback,
                          [f.reason.kind for f in result.report.findings])
            with self.assertRaises(L.LitchiError):
                source.convert_to(target, on_loss=L.OnLoss.Fail)

    def test_spreadsheet_finding_vocabulary(self) -> None:
        def findings(path: str, target: L.FileFormat) -> list[L.ConversionFinding]:
            return L.open(fixture(path)).convert_to(target).report.findings

        macros = findings("microsoft-office/excel/excel-recorded-macro.xls", L.FileFormat.Xlsx)
        macro = next(f for f in macros if f.category is L.Category.Macros)
        self.assertIs(macro.reason.kind, L.ReasonKind.RequiresXlsm)
        self.assertEqual(macro.reason.extension, ".xlsm")
        charts = findings("ole/xls/WithThreeCharts.xls", L.FileFormat.Xlsx)
        chart = next(f for f in charts if f.reason.kind is L.ReasonKind.ChartFeature)
        self.assertIsInstance(chart.reason.chart_feature, L.ChartFeature)
        threads = findings("poi/test-data/spreadsheet/right-to-left.xlsx", L.FileFormat.Xls)
        self.assertTrue(any(f.reason.kind is L.ReasonKind.ThreadedConversation for f in threads))
        scenarios = findings("libreoffice-core/sc/qa/unit/data/xlsx/tdf97598_scenarios.xlsx", L.FileFormat.Xls)
        self.assertTrue(any(f.category is L.Category.Scenarios for f in scenarios))

    def test_convert_to_returns_bytes_and_report(self) -> None:
        source = L.create(L.FileFormat.Docx).add(
            "/body", L.ElementKind.Paragraph, {"text": "converted"}
        )[0]
        converted = source.convert_to(L.FileFormat.Doc)
        self.assertEqual(source.convert_to(L.FileFormat.Doc, verify_output=False).output, converted.output)
        self.assertIsInstance(converted.output, bytes)
        self.assertEqual(converted.target, L.FileFormat.Doc)
        self.assertEqual(L.open_bytes(converted.output).text().rstrip("\r\n"), source.text().rstrip("\r\n"))

    def test_explicit_biff8_upgrade_returns_typed_findings(self) -> None:
        source = L.open(fixture("govdocs1/xls/600796.xls"))
        with self.assertRaises(L.LitchiError):
            source.convert_to(L.FileFormat.Xls)
        converted = source.convert_to(L.FileFormat.Xls, upgrade_biff8=True)
        records = [f.location for f in converted.report.findings
                   if f.location.kind is L.LocationKind.BiffRecords]
        self.assertTrue(records)
        count = records[0].count
        assert count is not None
        self.assertGreater(count, 0)
        self.assertIsInstance(records[0].offset, int)
        self.assertIn("SPTR S-BAND ANTENNA", L.open_bytes(converted.output).text())
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "upgrade.xls")
            source.export(path, upgrade_biff8=True)
            with self.assertRaises(L.LitchiError):
                source.export(path, upgrade_biff8=True)
            self.assertEqual(L.open(path).text(), L.open_bytes(converted.output).text())

    def test_export_uses_destination_extension_and_reopens(self) -> None:
        source = L.create(L.FileFormat.Docx).add(
            "/body", L.ElementKind.Paragraph, {"text": "exported"}
        )[0]
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "converted.doc")
            exported = source.export(path, verify_output=False)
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

    def test_output_check_controls_output_only_findings(self) -> None:
        source = L.open(fixture("microsoft-office/word/word-recorded-macro.doc"))
        verified = source.convert_to(L.FileFormat.Docx)
        self.assertTrue(verified.report.findings)
        with self.assertRaises(L.LitchiError):
            source.convert_to(L.FileFormat.Docx, on_loss=L.OnLoss.Fail)
        unchecked = source.convert_to(
            L.FileFormat.Docx, on_loss=L.OnLoss.Fail, verify_output=False
        )
        self.assertFalse(unchecked.report.findings)
        self.assertEqual(unchecked.output, verified.output)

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
        # The chart becomes a Graph object with Graph's default styling.
        self.assertIs(finding.severity, L.Severity.Degraded)
        self.assertIsInstance(finding.location, L.ConversionLocation)
        self.assertIsInstance(finding.location.kind, L.LocationKind)
        self.assertIs(finding.reason.kind, L.ReasonKind.Approximated)
        self.assertIsNone(finding.reason.limit)
        self.assertIsNone(finding.reason.source_image)

    def test_conversion_limits_reject_bool_negative_and_overflow(self) -> None:
        source = L.create(L.FileFormat.Docx)
        with tempfile.TemporaryDirectory() as directory:
            operations: tuple[tuple[str, Callable[[int | bool], object]], ...] = (
                (
                    "max_input_bytes",
                    lambda value: source.convert_to(L.FileFormat.Doc, max_input_bytes=value),
                ),
                (
                    "max_output_bytes",
                    lambda value: source.convert_to(L.FileFormat.Doc, max_output_bytes=value),
                ),
                (
                    "max_findings",
                    lambda value: source.convert_to(L.FileFormat.Doc, max_findings=value),
                ),
                (
                    "max_xml_attributes",
                    lambda value: source.convert_to(
                        L.FileFormat.Doc, max_xml_attributes=value
                    ),
                ),
                (
                    "max_input_bytes (export)",
                    lambda value: source.export(
                        os.path.join(directory, "limits.doc"), max_input_bytes=value
                    ),
                ),
                (
                    "max_output_bytes (export)",
                    lambda value: source.export(
                        os.path.join(directory, "limits.doc"), max_output_bytes=value
                    ),
                ),
                (
                    "max_findings (export)",
                    lambda value: source.export(
                        os.path.join(directory, "limits.doc"), max_findings=value
                    ),
                ),
                (
                    "max_xml_attributes (export)",
                    lambda value: source.export(
                        os.path.join(directory, "limits.doc"), max_xml_attributes=value
                    ),
                ),
            )
            for parameter, operation in operations:
                for value in (True, -1, 1 << 100):
                    with self.subTest(parameter=parameter, value=value):
                        with self.assertRaises(L.PropertyError) as caught:
                            operation(value)
                        self.assertIn(parameter.split(" ", 1)[0], caught.exception.message)

        converted = source.convert_to(
            L.FileFormat.Doc,
            max_input_bytes=len(source.to_bytes()),
            max_output_bytes=1 << 30,
            max_findings=0,
            max_xml_attributes=250_000,
        )
        self.assertIsInstance(converted.output, bytes)


if __name__ == "__main__":
    unittest.main()
