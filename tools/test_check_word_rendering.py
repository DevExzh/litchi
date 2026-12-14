"""Regression tests for Poppler output and page visibility."""
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from xml.etree import ElementTree

from PIL import Image

from tools.gate import check_word_rendering as gate


class RenderingTests(unittest.TestCase):
    def test_all_property_combinations_require_a_finding_or_a_matching_render(self):
        with tempfile.TemporaryDirectory() as temp:
            combinations = [(path, target, expected)
                            for path, target, expected in gate.context_cases(Path(temp))
                            if "combinations" in path.parts]
            self.assertEqual(len(combinations), 1542)
            self.assertEqual(len({path for path, _, _ in combinations}), 771)
            self.assertTrue(all(path.is_file() and expected == "valid"
                                for path, _, expected in combinations))

    def test_implicit_values_are_covered_on_both_word_routes(self):
        with tempfile.TemporaryDirectory() as temp:
            inputs = {(path, target) for path, target, expected in gate.context_cases(Path(temp))
                      if "defaults" in path.parts and expected == "valid"}
            self.assertEqual(len(inputs), 2496)
            for path, _ in inputs:
                self.assertIn((path, "docx"), inputs)
                self.assertIn((path, "doc"), inputs)

    def test_application_defaults_are_exercised_on_each_route(self):
        with tempfile.TemporaryDirectory() as temp:
            inputs = {(p.name, t): expected for p, t, expected in gate.context_cases(Path(temp))
                      if "application-defaults" in p.parts}
            self.assertEqual(len(inputs), 24)
            for target in ("doc", "docx"):
                self.assertEqual(inputs["locale-widows2.fodt", target], "ImplicitPageSize")
                self.assertEqual(inputs["packaged-kerning.odt", target], "ImplicitKerning")
            self.assertEqual(inputs["japanese-implicit-size.rtf", "docx"], "ImplicitEastAsianSize")
            self.assertEqual(inputs["japanese-explicit-size-control.rtf", "docx"], "ImplicitLanguage")

    def test_import_ambiguity_examples_have_exact_expectations(self):
        with tempfile.TemporaryDirectory() as temp:
            cases = {(p.parent.name, p.name, target): expected
                     for p, target, expected in gate.context_cases(Path(temp))
                     if "imports" in p.parts or "odt-values" in p.parts}
        self.assertEqual(len(cases), 2 * 1408)
        for target in ("docx", "doc"):
            for source, expected in [
                ("dd-style-big-first.fodt", "DuplicateStyleName"),
                ("dd-style-big-first-pkg.odt", "DuplicateStyleName"),
                ("dd-style-text-family-first.fodt", "required"),
                ("ct-nosemi.rtf", "UnterminatedColorEntry"),
                ("nosemi-2nd.rtf", "UnterminatedColorEntry"),
                ("nosemi-space.rtf", "UnterminatedColorEntry"),
                ("nw-0pt.fodt", "InsufficientTextArea"),
                ("nw-1pt.fodt", "InsufficientTextArea"),
                ("nh-12pt.fodt", "InsufficientTextArea"),
            ]:
                self.assertEqual(cases["import-checks", source, target], expected)
            self.assertEqual(cases["page-area", "nw-72pt.fodt", target], "required")

    def test_signed_lengths_are_refusals_for_both_word_targets(self):
        with tempfile.TemporaryDirectory() as temp:
            cases = {(path.name, target): result
                     for path, target, result in gate.context_cases(Path(temp))
                     if "numeric-layout" in path.parts}
        self.assertEqual(len(cases), 10)
        for name, target in cases:
            self.assertIn((name, "docx"), cases)
            self.assertIn((name, "doc"), cases)
            self.assertEqual(cases[name, target], "refuse")

    def test_renderer_locale_is_independent_of_parent(self):
        with tempfile.TemporaryDirectory() as temp, patch.object(gate, "extract"):
            for i, locale in enumerate(gate.LOCALES):
                with patch.dict(gate.os.environ, LANG=locale, LC_ALL=locale):
                    for renderer in (None, "wrapper"):
                        with patch.object(gate, "run") as run:
                            gate.render(Path("in.fodt"), Path(temp) / f"{renderer}{i}", renderer)
                            env = run.call_args.kwargs["env"]
                            self.assertEqual((env["LANG"], env["LC_ALL"]),
                                             ("en_US.UTF-8", "en_US.UTF-8"))
                            self.assertEqual(gate.os.environ["LC_ALL"], locale)

    def test_locale_decisions_must_agree_even_if_each_is_valid_alone(self):
        case = ("input.fodt", "docx", "valid")
        with patch.object(gate, "check", side_effect=["rendered", "rendered", "ImplicitLanguage"]) as check:
            with self.assertRaisesRegex(ValueError, "locale decisions differ"):
                gate.check_locales(case, None)
            self.assertEqual([call.args[2] for call in check.call_args_list], list(gate.LOCALES))

    def test_all_neutral_paragraph_and_margin_repros_require_refusal(self):
        with tempfile.TemporaryDirectory() as temp:
            items = {(p.name, target): expected
                     for p, target, expected in gate.context_cases(Path(temp))
                     if "layout-and-script" in p.parts}
        self.assertEqual(len(items), 12)
        for target in ("docx", "doc"):
            for name in ("margin-shorthand-left.fodt", "margin-shorthand-left-pkg.odt",
                         "margin-shorthand-top.fodt"):
                self.assertEqual(items[name, target], "ImplicitPageMargins")
            for name in ("w-bullets.fodt", "w-emdash.fodt", "w-euro.fodt"):
                self.assertEqual(items[name, target], "ImplicitLanguage")

    def test_reject_renderer_that_ignores_the_cjk_profile(self):
        self.assertEqual(gate.LOCALES, ("en_US.UTF-8", "C.UTF-8", "zh_TW.UTF-8"))
        letter = (None, [], [gate.Page(612, 792, [])], [])
        a4 = (None, [], [gate.Page(595, 842, [])], [])
        xml = '<font name="Serif" size="12"><char c="€"/></font>'
        with patch.object(gate, "render", side_effect=[letter, a4, a4] * 2), \
                patch.object(gate, "run", return_value=xml), patch("builtins.print"):
            with self.assertRaisesRegex(ValueError, "C and CJK"):
                gate.verify_render_locales(Path("."), "wrapper")

    def test_reject_renderer_that_forces_one_paper_locale(self):
        letter = (None, [], [gate.Page(612, 792, [])], [])
        with patch.object(gate, "render", return_value=letter):
            with self.assertRaisesRegex(ValueError, "expected Letter and A4"):
                gate.verify_render_locales(Path("."), "wrapper")

    def test_second_locale_reaches_the_renderer_and_converter(self):
        with tempfile.TemporaryDirectory() as temp, patch.object(gate, "extract"):
            with patch.object(gate, "run") as run:
                gate.render(Path("test.odt"), Path(temp) / "out", "wrapper", "C.UTF-8")
                self.assertEqual(run.call_args.kwargs["env"]["LC_ALL"], "C.UTF-8")
            with patch.object(gate.subprocess, "run",
                              return_value=SimpleNamespace(returncode=0, stdout=b"{}")) as run:
                gate.convert("cli", "src", "dst", locale="C.UTF-8")
                self.assertEqual(run.call_args.kwargs["env"]["LC_ALL"], "C.UTF-8")

    def test_page_selection_and_alignment_inputs_run_for_both_targets(self):
        with tempfile.TemporaryDirectory() as temp:
            items = {(p.name, t): status for p, t, status in gate.context_cases(Path(temp))
                     if "body-layout" in p.parts}
            self.assertEqual(len(items), 12)
            for target in ("docx", "doc"):
                for name in ("master-not-standard.fodt", "master-not-standard-pkg.odt"):
                    self.assertEqual(items[name, target], "ImplicitPageSize")
                for side in ("right", "center"):
                    self.assertEqual(items[f"trailing-space-{side}.fodt", target], "readback")
                self.assertEqual(items["implicit-margins.fodt", target], "ImplicitPageMargins")

    def test_namespaced_boxes_and_a_late_word(self):
        xml = b'<html xmlns="http://www.w3.org/1999/xhtml"><page width="612" height="792">' + (
            b'<word xMin="72" xMax="96" yMin="60" yMax="72">Pear</word>' * 101
        ) + b"</page></html>"
        text = ["Pear" * 101]
        boxes = gate.word_boxes(xml, text)
        self.assertEqual(boxes[0].words[0], (72, 60, 24, 12))
        shifted = gate.word_boxes(xml, text)
        shifted[0].words[-1] = (520, 60, 24, 12)
        self.assertIn("word 100", gate.compare((None, text, boxes, []),
                                                (None, text, shifted, [])))
        with self.assertRaisesRegex(ValueError, "no word boxes"):
            gate.word_boxes(b"<doc><page/></doc>", ["Pear"])

    def test_blank_and_moved_ink(self):
        blank = Image.new("RGB", (512, 512), "white")
        left, right = blank.copy(), blank.copy()
        left.paste("black", (0, 5, 30, 20))
        right.paste("black", (320, 5, 350, 20))
        self.assertIsNone(gate.raster_difference(left, left))
        self.assertIn("visible pixels", gate.raster_difference(left, blank))
        self.assertIn("position", gate.raster_difference(left, right))
        with patch.object(gate, "raster", side_effect=[left, left, left, blank]):
            pages = (None, ["", ""], [gate.Page(512, 512, [])] * 2, [])
            self.assertIn("page 2", gate.compare(pages, pages))

    def test_strict_loss_can_precede_permissive_writer_limit(self):
        limited = (1, {"code": "limit_exceeded"})
        refused = (5, {"error": "conversion refused a loss"})
        args = SimpleNamespace(cli="unused")
        with patch.object(gate, "convert", side_effect=[limited, refused]):
            self.assertEqual(gate.check(("input.rtf", "doc", "loss"), args), "limit_exceeded")
        with patch.object(gate, "convert", side_effect=[limited, refused]):
            with self.assertRaisesRegex(ValueError, "unexpected publication failure"):
                gate.check(("input.rtf", "doc", "ok"), args)

    def test_post_write_refusal_requires_the_exact_loss_reason(self):
        normal = (0, {"findings_retained": 0, "findings_omitted": 0})
        loss = "conversion refused a loss: Sections Degraded at Document: "
        refused = (5, {"error": loss + "OutputNotEquivalent"})
        args = SimpleNamespace(cli="unused")
        for expected in ("readback", "valid"):
            with patch.object(gate, "convert", side_effect=[normal, refused]):
                self.assertEqual(gate.check(("input.rtf", "doc", expected), args), "readback")
        wrong = (5, {"error": loss + "UnverifiedRendering"})
        for expected, failure in (("required", refused), ("readback", wrong)):
            with patch.object(gate, "convert", side_effect=[normal, failure]):
                with self.assertRaisesRegex(ValueError, "unexpected strict failure"):
                    gate.check(("input.rtf", "doc", expected), args)

    def test_local_ink_below_the_global_threshold(self):
        plain = Image.new("RGB", (512, 512), "white")
        plain.paste("black", (0, 0, 500, 45))
        marked = plain.copy()
        marked.paste("black", (15, 110, 22, 120))
        page = gate.Page(256, 256, [(7, 55, 5, 5)])
        self.assertIn("visibility", gate.raster_difference(plain, marked, page, page))
        self.assertIn("localized", gate.raster_difference(marked, plain))
        colored = marked.copy()
        colored.paste("blue", (15, 110, 22, 120))
        self.assertIn("color", gate.raster_difference(marked, colored, page, page))

    def test_missing_glyphs_in_an_otherwise_unchanged_amount(self):
        page = gate.Page(120, 40, [(0, 5, 100, 10)])
        value = "-7400.00"

        def painted(hidden=None):
            bitmap = Image.new("RGB", (120, 40), "white")
            chars = []
            for i, char in enumerate(value):
                x = i * 10
                color = "#ffffff" if i == hidden else "#000000"
                size = (2, 2) if char == "." else (6, 2 if char == "-" else 10)
                w, h = size
                bitmap.paste(color, (x, 5, x + w, 5 + h))
                chars.append(f'<char c="{char}" color="{color}" '
                             f'quad="{x} 5 {x+w} 5 {x} {5+h} {x+w} {5+h}"/>')
            return bitmap, gate.numeric_glyphs("<line>" + "".join(chars) + "</line>")

        image, glyphs = painted()
        self.assertEqual(len(glyphs), len(value))
        self.assertIsNone(gate.numeric_difference(image, image, page, page, glyphs, glyphs))
        for index in (0, 5, 2):
            with self.subTest(glyph=value[index]):
                changed, recolored = painted(index)
                self.assertIn("color", gate.numeric_difference(
                    image, changed, page, page, glyphs, recolored))
                self.assertIn("visibility", gate.numeric_difference(
                    image, changed, page, page, glyphs, glyphs))

    def test_emphasis_changes_with_unchanged_amount_and_advance(self):
        def amount(change=None, affected=None):
            glyphs = []
            for i, char in enumerate("-7400.00"):
                suffix = change if i == affected or affected is None else None
                font = "Serif" + (suffix or "")
                glyphs.append(f'<font name="{font}" size="12">'
                              f'<char c="{char}" quad="0 0 6 0 0 10 6 10"/></font>')
            return ElementTree.fromstring("<line>" + "".join(glyphs) + "</line>")

        original = amount()
        self.assertIsNone(gate.style_difference(original, amount()))
        for style, position in [("-Bold", None), ("-Italic", None), ("-Bold", 2)]:
            self.assertIn("face", gate.style_difference(original, amount(style, position)))

    def test_transformed_underlines_and_strikes_on_an_amount(self):
        def pages(offset):
            path = (f'<stroke_path transform="1 0 0 -1 12 20"><moveto x="0" y="{offset}"/>'
                    f'<lineto x="48" y="{offset}"/></stroke_path>')
            boxes = [gate.Page(80, 80, [(12, 10, 48, 12)])]
            trace = ("<document><page>" + path + "</page></document>").encode()
            gate.image_extents(trace, boxes)
            return None, ["-7400.00"], boxes, []

        clean, underline, strike = pages(15), pages(-1), pages(3)
        for a, b in [(clean, underline), (clean, strike), (strike, underline)]:
            self.assertIn("word 0 line decoration", gate.compare(a, b))

    def test_image_trace_keeps_page_numbers_across_empty_pages(self):
        with tempfile.TemporaryFile() as trace:
            trace.write(b'<document xmlns="urn:trace"><page/><page><group>'
                        b'<fill_image transform="1 0 0 2 3 4"/></group></page>'
                        b'<page><fill_image transform="1 0 0 2 5 6"/></page></document>')
            trace.seek(0)
            self.assertEqual(gate.image_extents(trace), [(2, 1, 2, 3, 4), (3, 1, 2, 5, 6)])

    def test_image_extent_uses_placed_transform(self):
        data = b'<document><page><fill_image transform="72 0 0 144 30 40"/></page></document>'
        original = gate.image_extents(data)
        self.assertEqual(original, [(1, 72, 144, 30, 40)])
        for matrix, same in [(b"72 0 0 143.9", True), (b"0 72 -144 0", True),
                             (b"72 0 0 140", False)]:
            other = gate.image_extents(data.replace(b"72 0 0 144", matrix))
            result = gate.compare((None, [], [], original), (None, [], [], other))
            self.assertEqual(result is None, same)


if __name__ == "__main__":
    unittest.main()
