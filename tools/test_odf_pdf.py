"""Independent controls for text movement and clipped spreadsheet ink."""

import tempfile
import unittest
from pathlib import Path

from tools.odf_pdf import pages
from tools.test_strict_odf_conversion import differences


def cell_pdf(path, baseline, edge):
    """One printed cell with a fixed left edge and a movable right clip."""
    text = f"q 0 0 {edge} 100 re W n BT /F 14 Tf 10 {baseline} Td (WWWW) Tj ET Q"
    objects = [
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Contents 4 0 R "
        "/Resources << /Font << /F 5 0 R >> >> >>",
        f"<< /Length {len(text)} >>\nstream\n{text}\nendstream",
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    pdf = "%PDF-1.5\n"
    offsets = ["0000000000 65535 f "]
    for index, obj in enumerate(objects, 1):
        offsets.append(f"{len(pdf):010} 00000 n ")
        pdf += f"{index} 0 obj\n{obj}\nendobj\n"
    start = len(pdf)
    pdf += "xref\n0 6\n" + "\n".join(offsets)
    pdf += f"\ntrailer\n<< /Root 1 0 R /Size 6 >>\nstartxref\n{start}\n%%EOF\n"
    path.write_bytes(pdf.encode("ascii"))
    return pages(path, True)[0]


class PrintComparison(unittest.TestCase):
    def test_cell_edge_can_cut_the_same_word_at_the_same_position(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "cell.pdf"
            full = cell_pdf(path, 50, 72)
            cut = cell_pdf(path, 50, 60)
            self.assertEqual(full["words"], cut["words"])
            self.assertFalse(full["clipped"])
            self.assertTrue(cut["clipped"])
            self.assertNotEqual(full["200"], cut["200"])

    def test_word_positions_have_an_absolute_point_tolerance(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "cell.pdf"
            original = cell_pdf(path, 50, 72)["words"]
            near = cell_pdf(path, 50.03, 72)["words"]
            shifted = cell_pdf(path, 50.2, 72)["words"]
            self.assertFalse(list(differences(original, near, "/pages/0/words")))
            self.assertTrue(list(differences(original, shifted, "/pages/0/words")))
            self.assertTrue(list(differences(original, near, "/semantic/geometry")))
