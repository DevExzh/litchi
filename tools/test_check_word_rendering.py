"""Regression tests for Poppler output and page visibility."""
import unittest
from types import SimpleNamespace
from unittest.mock import patch

from PIL import Image

from tools.gate import check_word_rendering as gate


class RenderingTests(unittest.TestCase):
    def test_namespaced_boxes_and_a_late_word(self):
        xml = b'<html xmlns="http://www.w3.org/1999/xhtml"><page>' + (
            b'<word xMin="72" xMax="96" yMin="60" yMax="72">Pear</word>' * 101
        ) + b"</page></html>"
        text = ["Pear" * 101]
        boxes = gate.word_boxes(xml, text)
        self.assertEqual(boxes[0][0], (72, 60, 24, 12))
        shifted = gate.word_boxes(xml, text)
        shifted[0][-1] = (520, 60, 24, 12)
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
            pages = (None, ["", ""], [[], []], [])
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

    def test_image_extent_uses_resolution(self):
        data = b"page num type\n---\n1 0 image 96 96 rgb 3 8 image no 3 0 96 96 50B 1%\n"
        original = gate.image_extents(data)
        shrunk = gate.image_extents(data.replace(b"96 96 50B", b"960 960 50B"))
        self.assertEqual(original, [(1, 72, 72)])
        self.assertIn("image extent", gate.compare((None, [], [], original),
                                                    (None, [], [], shrunk)))


if __name__ == "__main__":
    unittest.main()
