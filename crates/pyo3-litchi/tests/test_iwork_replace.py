"""Literal replacement through the Python iWork adapters."""

import unittest

from _support import L, fixture


class IworkReplaceTests(unittest.TestCase):
    def test_iwork_replace(self) -> None:
        for path, term in [
            ("pages/body-sections-unicode.pages", "Pages"),
            ("keynote/basic.key", "Keynote"),
            ("numbers/basic.numbers", "Numbers"),
        ]:
            file = L.open(fixture("iwork/" + path))
            changed = file.replace("/", term.lower(), "REVISED", match_case=False, whole_word=True)
            self.assertIn("REVISED", L.open_bytes(changed.to_bytes()).text())
            self.assertIn(term, file.text())
