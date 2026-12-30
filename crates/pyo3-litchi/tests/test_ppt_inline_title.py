"""Inline PPT titles round-trip through the Python API and CLI."""

import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path

from _support import L, fixture

SOURCE = "microsoft-office/powerpoint/powerpoint-text-table.ppt"
SLIDE = "/slide[1]"
ORIGINAL = "Native PowerPoint feature fixture"
REPLACEMENT = "Reviewer replacement"
CLI = os.environ.get("LITCHI_CLI")


class InlineTitleTests(unittest.TestCase):
    def test_set_and_apply_preserve_inline_titles(self) -> None:
        file = L.open(fixture(SOURCE))
        original = file.to_bytes()
        for title in (REPLACEMENT, ORIGINAL, "  First\nSecond  "):
            direct = file.set(SLIDE, {"title": title})
            applied = file.apply({"command": "set", "path": SLIDE, "props": {"title": title}})
            self.assertEqual(applied.changed, title != ORIGINAL)
            self.assertEqual(direct.to_bytes(), applied.file.to_bytes())
            expected = title.replace("\n", "\v")
            self.assertEqual(direct.get(SLIDE, 0).get("format", {}).get("title"), expected)
            self.assertEqual(direct.set(SLIDE, {"title": expected}).to_bytes(), direct.to_bytes())
            with self.assertRaises(L.PropertyError) as combined:
                file.apply({"command": "set", "path": SLIDE, "props": {"title": title, "hidden": True}})
            self.assertEqual(combined.exception.code, L.ErrorCode.UnsupportedProperty)
            self.assertEqual(combined.exception.item, 0)
            self.assertEqual(file.to_bytes(), original)

    @unittest.skipUnless(CLI, "set LITCHI_CLI to check the CLI warning policy with Python readback")
    def test_cli_policy_and_python_publication_agree(self) -> None:
        assert CLI
        source = fixture(SOURCE)
        file = L.open(source)
        original = file.to_bytes()
        diagnostic = {"code": "unsupported_property", "property": "title", "item": 0,
                      "error": "set the slide title separately from slide settings"}
        for title, warn, hide in ((REPLACEMENT, False, False), (REPLACEMENT, True, False),
                                  (REPLACEMENT, True, True), (REPLACEMENT, False, True),
                                  (ORIGINAL, False, False)):
            with self.subTest(title=title, warn=warn, hide=hide), tempfile.TemporaryDirectory() as tmp:
                output = Path(tmp) / "edited.ppt"
                args = [CLI, "set", source, SLIDE, "--prop", f"title={title}"]
                if hide:
                    args.extend(["--prop", "hidden=true"])
                if warn:
                    args.extend(["--unsupported", "warn"])
                result = subprocess.run([*args, "--out", str(output), "--json"],
                                        capture_output=True, text=True, check=False)
                self.assertEqual(result.returncode, (9 if warn else 4) if hide else 0, result.stderr)
                report = json.loads(result.stdout or result.stderr)
                if not hide:
                    self.assertEqual(output.read_bytes(), file.set(SLIDE, {"title": title}).to_bytes())
                    self.assertEqual(L.open(str(output)).get(SLIDE, 0).get("preview"), title)
                elif warn:
                    self.assertEqual(report["results"][0]["warnings"], [diagnostic])
                    expected = file.set(SLIDE, {"hidden": True})
                    self.assertEqual(output.read_bytes(), expected.to_bytes())
                    self.assertEqual(L.open(str(output)).get(SLIDE, 0).get("preview"), ORIGINAL)
                else:
                    self.assertEqual(report, diagnostic)
                    self.assertFalse(output.exists())
                self.assertEqual(file.to_bytes(), original)
