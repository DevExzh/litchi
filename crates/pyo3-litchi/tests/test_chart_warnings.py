"""PPT chart content keeps the preview and tells Python callers to refresh it."""

import unittest
import warnings

from _support import L, fixture
from litchi_py.types import SetItem


CHART = "/slide[27]/chart[1]"
SET: SetItem = {"command": "set", "path": CHART, "props": {"axisTitle": "Cases"}}


class ChartWarnings(unittest.TestCase):
    def setUp(self) -> None:
        self.deck = L.open(fixture("poi/test-data/slideshow/bug61881.ppt"))

    def test_single_changes_and_no_ops(self) -> None:
        with self.assertWarnsRegex(UserWarning, "preview"):
            changed = self.deck.set(CHART, {"axisTitle": "Cases"})
        with self.assertWarnsRegex(UserWarning, "preview"):
            applied = self.deck.apply(SET)
        assert applied.results is not None
        notice, = applied.results[0].warnings
        self.assertEqual(notice.code, L.ErrorCode.StalePreview)
        self.assertIn("preview", notice.message)
        self.assertIsNone(notice.property)
        self.assertEqual(notice.item, 0)

        with warnings.catch_warnings():
            warnings.simplefilter("error")
            same = changed.set(CHART, {"axisTitle": "Cases"})
            self.assertEqual(same.to_bytes(), changed.to_bytes())
            unchanged = changed.apply(SET)
            assert unchanged.results is not None
            self.assertFalse(unchanged.changed)
            self.assertEqual(unchanged.results[0].warnings, [])
            changed.edit(lambda tx: tx.set(CHART, {"axisTitle": "Cases"}))
            changed.set(CHART, {"alt": "Totals"})

    def test_batch_and_edit(self) -> None:
        result = self.deck.batch([SET, SET])
        assert result.results is not None
        self.assertEqual([r.warnings[0].code for r in result.results if r.warnings],
                         [L.ErrorCode.StalePreview])
        self.assertEqual(result.results[1].warnings, [])

        with self.assertWarnsRegex(UserWarning, "preview"):
            self.deck.edit(lambda tx: tx.set(CHART, {"axisTitle": "Cases"}))
        with warnings.catch_warnings(record=True) as seen:
            warnings.simplefilter("always")
            with self.deck.edit() as edit:
                edit.set(CHART, {"axisTitle": "Cases"})
                edit.get(CHART)
                edit.set(CHART, {"alt": "Totals"})
                self.assertEqual(len(seen), 0)
            edit.commit()
            self.assertEqual(len(seen), 1)
            self.assertIn("preview", str(seen[0].message))

    def test_discarded_edit_does_not_warn(self) -> None:
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            with self.assertRaisesRegex(ValueError, "discard"):
                with self.deck.edit() as edit:
                    edit.set(CHART, {"axisTitle": "Cases"})
                    edit.get(CHART)
                    raise ValueError("discard")
