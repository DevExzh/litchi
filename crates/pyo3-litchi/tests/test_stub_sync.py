"""The stubs, the package layout and the README agree with the runtime.

``mypy.stubtest`` compares ``litchi_py`` (its Python modules and the
``_native.pyi`` stub of the extension) with the imported package: every
name, signature, default, property and class flag. Its allowlist,
``stubtest-allowlist.txt``, names each tolerated difference with its
reason. The test is skipped where mypy is not installed; CI installs it.

The other tests check what stubtest does not: ``__all__``, that the typing
files ship inside the package (as a wheel installs them), and that the
README's API reference names only API that exists.
"""

from __future__ import annotations

import importlib.util
import os
import site
import subprocess
import sys
import unittest
from pathlib import Path

from _support import CRATE_DIR, KNOWN_README_ONLY_API, L, module_dir, readme_api_references, runtime_has

ALLOWLIST = CRATE_DIR / "stubtest-allowlist.txt"
PYPROJECT = CRATE_DIR / "pyproject.toml"


class StubtestTests(unittest.TestCase):
    @unittest.skipIf(importlib.util.find_spec("mypy") is None, "mypy is not installed")
    def test_stubtest_passes(self) -> None:
        env = dict(os.environ)
        # A staged package (run_tests.sh) is found through PYTHONPATH; an
        # installed wheel is in site-packages already, which must not be put
        # on PYTHONPATH (mypy would read its other modules as user code).
        if module_dir() not in site.getsitepackages():
            env["PYTHONPATH"] = os.pathsep.join(
                part for part in (module_dir(), env.get("PYTHONPATH", "")) if part
            )
        result = subprocess.run(
            [
                sys.executable,
                "-m",
                "mypy.stubtest",
                "litchi_py",
                "--allowlist",
                str(ALLOWLIST),
                "--mypy-config-file",
                str(PYPROJECT),
            ],
            capture_output=True,
            text=True,
            env=env,
            cwd=CRATE_DIR,
            timeout=600,
        )
        self.assertEqual(result.returncode, 0, result.stdout[-4000:] + result.stderr[-2000:])


class PackageTests(unittest.TestCase):
    def test_dunder_all_is_the_public_namespace(self) -> None:
        public = {
            name
            for name in vars(L)
            if not name.startswith("_") and name not in {"types", "vocabulary", "annotations"}
        }
        self.assertEqual(sorted(L.__all__), sorted(public))

    def test_typing_files_ship_inside_the_package(self) -> None:
        package = Path(L.__file__).parent
        for name in ("py.typed", "_native.pyi", "__init__.py", "types.py", "vocabulary.py"):
            with self.subTest(file=name):
                self.assertTrue((package / name).is_file(), f"{name} is not in {package}")


class ReadmeSyncTests(unittest.TestCase):
    def test_readme_api_reference_modulo_known_drift(self) -> None:
        references = readme_api_references()
        if not references:
            self.skipTest("docs/python.md has no API Reference section")
        missing = {ref for ref in references if not runtime_has(*ref)}
        self.assertEqual(missing - KNOWN_README_ONLY_API, set(), "README documents missing API")


if __name__ == "__main__":
    unittest.main()
