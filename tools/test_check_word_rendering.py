"""Regression tests for Poppler output and page visibility."""
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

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
