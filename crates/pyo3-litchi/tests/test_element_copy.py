"""Copy a slide and a drawing through Python's three edit entry points."""
import unittest

from _support import L
from litchi_py import ElementKind, FileFormat


class CopyTests(unittest.TestCase):
    def test_copy_and_override(self) -> None:
        deck, slide = L.create(FileFormat.Pptx).add("/", ElementKind.Slide, {"layout": "Blank"})
        deck, shape = deck.add(slide, ElementKind.Shape, {"text": "One", "width": "2cm", "height": "1cm"})
        copied, new = deck.add("/", from_=slide, props={"name": "Draft"})
        self.assertEqual(str(new), "/slide[2]")
        with copied.edit() as edit:
            box = edit.add(new, from_=shape, props={"text": "Two"})
        self.assertEqual(str(box), "/slide[2]/shape[2]")
        self.assertEqual(edit.commit().file.get(box, 0).get("text"), "Two")
        result = copied.batch([{"command": "add", "parent": "/", "from": "/slide[2]"}])
        self.assertEqual(result.file.get("/slide[3]/shape[1]", 0).get("text"), "One")
