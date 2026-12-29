"""Password-to-open protection on unified File snapshots."""
from pathlib import Path
import tempfile
import unittest

import litchi_py as L


class PasswordTest(unittest.TestCase):
    def test_unlock_edit_save(self) -> None:
        source = Path(__file__).resolve().parents[3] / "test-data/microsoft-office/excel/excel-encrypted.xlsx"
        locked = L.open(source)
        self.assertTrue(locked.locked)
        with self.assertRaises(ValueError) as caught:
            locked.unlock("incorrect-entry")
        self.assertNotIn("incorrect-entry", str(caught.exception))
        file = locked.unlock("OfficeFixture42!")
        self.assertTrue(locked.locked)
        self.assertFalse(file.locked)
        self.assertEqual(file.to_bytes(), source.read_bytes())
        edited = file.set("/sheet[1]/A1", {"value": "Revised"})
        self.assertNotIn("OfficeFixture42!", str(edited.dump(strict=False)))
        again = L.open_bytes(edited.to_bytes()).unlock("OfficeFixture42!")
        self.assertIn("Revised", again.text())
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "saved.xlsx"
            edited.save_as(path, new_password="new-entry")
            self.assertIn("Revised", L.open(path).unlock("new-entry").text())
            edited.save(path, remove_password=True)
            self.assertIn("Revised", L.open(path).text())
