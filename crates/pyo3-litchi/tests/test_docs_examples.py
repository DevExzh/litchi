"""The examples of ``docs/python.md`` run and type-check.

Every fenced ``python`` block of the page is executed, in its own namespace,
in a temporary directory that holds the files the examples open
(``report.docx``, ``data.xlsx``, ...: copies of small fixtures), and is
type-checked with ``mypy --strict``. An example that raises, or that the
type checker rejects, fails here, so the page cannot drift from the API.
"""

from __future__ import annotations

import contextlib
import importlib.util
import io
import os
import re
import shutil
import site
import subprocess
import sys
import tempfile
import unittest
from typing import Dict, List
from unittest.mock import patch

from _support import README_PATH, fixture, module_dir

#: The file names the examples open, and the fixture each is a copy of.
FILES: Dict[str, str] = {
    "report.docx": "ooxml/docx/Hyperlink.docx",
    "document.docx": "ooxml/docx/drawing.docx",
    "data.xlsx": "ooxml/xlsx/SimpleNormal.xlsx",
    "budget.xlsx": "microsoft-office/excel/excel-encrypted.xlsx",
    "workbook.xlsx": "ooxml/xlsx/SimpleNormal.xlsx",
    "presentation.pptx": "ooxml/pptx/sample.pptx",
    "slides.pptx": "ooxml/pptx/sample.pptx",
}

BLOCK = re.compile(r"^```python\n(.*?)^```$", re.S | re.M)


def examples() -> List[str]:
    """The page's ``python`` blocks, in order."""
    return BLOCK.findall(README_PATH.read_text(encoding="utf-8"))


@unittest.skipUnless(README_PATH.is_file(), "docs/python.md is absent")
class DocsExampleTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.mkdtemp(prefix="litchi-docs-")
        for name, relative in FILES.items():
            shutil.copyfile(fixture(relative), os.path.join(self.directory, name))

    def tearDown(self) -> None:
        shutil.rmtree(self.directory, ignore_errors=True)

    def test_the_page_has_examples(self) -> None:
        self.assertGreaterEqual(len(examples()), 5)

    @patch.dict(os.environ, INPUT_KEY="OfficeFixture42!", OUTPUT_KEY="revised-fixture")
    def test_every_example_runs(self) -> None:
        cwd = os.getcwd()
        os.chdir(self.directory)
        try:
            for index, code in enumerate(examples()):
                with self.subTest(example=index, first_line=code.splitlines()[0]):
                    with contextlib.redirect_stdout(io.StringIO()):
                        exec(compile(code, f"docs/python.md example {index}", "exec"), {})
        finally:
            os.chdir(cwd)

    @unittest.skipIf(importlib.util.find_spec("mypy") is None, "mypy is not installed")
    def test_every_example_type_checks(self) -> None:
        paths: List[str] = []
        for index, code in enumerate(examples()):
            path = os.path.join(self.directory, f"example_{index}.py")
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(code)
            paths.append(path)
        env = dict(os.environ)
        if module_dir() not in site.getsitepackages():
            env["MYPYPATH"] = module_dir()
        result = subprocess.run(
            [sys.executable, "-m", "mypy", "--strict", "--python-version", "3.10",
             "--no-incremental", "--cache-dir", os.devnull, *paths],
            capture_output=True,
            text=True,
            env=env,
            cwd=self.directory,
            timeout=600,
        )
        self.assertEqual(result.returncode, 0, result.stdout[-4000:] + result.stderr[-2000:])


if __name__ == "__main__":
    unittest.main()
