"""Render mixed-script DOC runs after two strict dump and replay cycles.

Set LITCHI_TEST_DOC_RENDERER to a program taking a DOC input and a PDF
output path. Poppler's pdftoppm compares the resulting pages as pixels.
"""

from __future__ import annotations

import base64
import hashlib
import os
import struct
import subprocess
import tempfile
import unittest
from pathlib import Path

from _support import L
from litchi_py import FileFormat


def pixels(data: bytes) -> bytes:
    with tempfile.TemporaryDirectory() as work:
        source, pdf = Path(work, "input.doc"), Path(work, "output.pdf")
        source.write_bytes(data)
        subprocess.run([os.environ["LITCHI_TEST_DOC_RENDERER"], source, pdf], check=True, timeout=120)
        pages = subprocess.check_output(["pdftoppm", "-r", "120", pdf], timeout=120)
        assert pages.startswith(b"P6")
        return hashlib.sha256(pages).digest()


@unittest.skipUnless(os.environ.get("LITCHI_TEST_DOC_RENDERER"), "requires a DOC renderer")
class DocFontRendering(unittest.TestCase):
    def check_replay(self, source: L.File) -> None:
        original = pixels(source.to_bytes())
        for _ in range(2):
            commands = source.dump(strict=True)
            result = L.create(FileFormat.Doc).batch(commands).file
            source = L.open_bytes(result.to_bytes())
            self.assertEqual(pixels(source.to_bytes()), original)
            self.assertEqual(source.dump(strict=True), commands)

    def test_inherited_east_asian_font(self) -> None:
        name = "MS Mincho\0ＭＳ 明朝\0".encode("utf-16-le")
        header = struct.pack("<HHBBhBB", 1, 0, 39 + len(name), 0x26, 400, 128, 10)
        table = base64.b64encode(header + bytes(34) + name).decode("ascii")
        source = L.create(FileFormat.Doc).batch([
            {"command": "meta", "dumpVersion": 2, "docFonts": table},
            {"command": "set", "path": "/body/p[1]", "props": {"text": "漢字 한글 テスト"}},
            {"command": "set", "path": "/body/p[1]/r[1]", "props": {"font": "Times New Roman"}},
        ]).file
        self.check_replay(source)

    def test_ascii_only_edit_leaves_hebrew_font_inherited(self) -> None:
        source = L.create(FileFormat.Doc).batch([
            {"command": "meta", "dumpVersion": 2},
            {"command": "set", "path": "/body/p[1]", "props": {"text": "עברית"}},
            {"command": "add", "parent": "/body", "type": "paragraph", "props": {"text": "control"}},
            {"command": "set", "path": "/body/p[2]/r[1]", "props": {"font": "Courier New"}},
        ]).file
        self.check_replay(source.set("/body/p[1]/r[1]", {"font": "Courier New"}))
