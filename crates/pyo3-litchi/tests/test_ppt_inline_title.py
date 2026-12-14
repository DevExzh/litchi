"""Inline PPT titles retain the same property error through every binding."""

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
    def test_set_and_apply_refuse_only_the_unknown_title_property(self) -> None:
        file = L.open(fixture(SOURCE))
        original = file.to_bytes()
        for title in (REPLACEMENT, ORIGINAL):
            with self.assertRaises(L.PropertyError) as direct:
                file.set(SLIDE, {"title": title})
            self.assertEqual(direct.exception.code, L.ErrorCode.UnsupportedProperty)
            self.assertEqual(direct.exception.message, "the element has no such property")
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
                      "error": "the element has no such property"}
        for title, warn, hide in ((REPLACEMENT, False, False), (REPLACEMENT, True, False),
                                  (REPLACEMENT, True, True), (ORIGINAL, False, False)):
            with self.subTest(title=title, warn=warn, hide=hide), tempfile.TemporaryDirectory() as tmp:
                output = Path(tmp) / "edited.ppt"
                args = [CLI, "set", source, SLIDE, "--prop", f"title={title}"]
                if hide:
                    args.extend(["--prop", "hidden=true"])
                if warn:
                    args.extend(["--unsupported", "warn"])
                result = subprocess.run([*args, "--out", str(output), "--json"],
                                        capture_output=True, text=True, check=False)
                self.assertEqual(result.returncode, 9 if warn else 4, result.stderr)
                report = json.loads(result.stdout or result.stderr)
                if warn:
                    self.assertEqual(report["results"][0]["warnings"], [diagnostic])
                    expected = file.set(SLIDE, {"hidden": True}) if hide else file
                    self.assertEqual(output.read_bytes(), expected.to_bytes())
                    self.assertEqual(L.open(str(output)).get(SLIDE, 0).get("preview"), ORIGINAL)
                else:
                    self.assertEqual(report, diagnostic)
                    self.assertFalse(output.exists())
                self.assertEqual(file.to_bytes(), original)
