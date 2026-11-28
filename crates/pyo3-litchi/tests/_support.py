"""Shared helpers for the litchi_py read-API oracle.

The oracle pins the read-only Python API of ``crates/pyo3-litchi`` as it
behaved before the bindings moved onto the unified
``litchi::File``. Run it with ``crates/pyo3-litchi/tests/run_tests.sh``. The
tests come in three tiers: contract, snapshot and known drift.

This module is a helper, not a test module: its name does not match the
``test*.py`` discovery pattern of unittest or pytest.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from functools import cache
from pathlib import Path
from typing import Dict, FrozenSet, List, Optional, Tuple

try:
    import litchi_py
except ImportError as exc:  # pragma: no cover - environment guard
    raise ImportError(
        "litchi_py is not importable. Build and stage it with "
        "crates/pyo3-litchi/tests/run_tests.sh, or install the wheel."
    ) from exc

from litchi_py import Document, Paragraph, Presentation, Table, Workbook
from litchi_py.types import JsonValue

TESTS_DIR = Path(__file__).resolve().parent
CRATE_DIR = TESTS_DIR.parent
REPO_ROOT = CRATE_DIR.parent.parent
TEST_DATA = Path(os.environ.get("LITCHI_TEST_DATA", str(REPO_ROOT / "test-data")))
STUB_PATH = CRATE_DIR / "python" / "litchi_py" / "_native.pyi"
#: The Python usage documentation; the crate README is a short stub.
README_PATH = REPO_ROOT / "docs" / "python.md"
#: The Rust golden files of the unified read API (litchi-ops): node views of
#: real fixtures and capability reports. The Python dicts must equal them.
GOLDEN_DIR = REPO_ROOT / "crates" / "litchi-ops" / "tests" / "golden"

L = litchi_py

# ---------------------------------------------------------------------------
# Format vocabularies
# ---------------------------------------------------------------------------

#: The 21 variants of the core ``litchi::FileFormat`` enum
#: (crates/litchi-core/src/detection/types.rs). The Python enum and the
#: stub converge on this set.
CORE_FORMAT_NAMES = frozenset(
    {
        "Doc", "Docx", "Ppt", "Pptx", "Xls", "Xlsx", "Xlsb", "Rtf",
        "Pages", "Keynote", "Numbers",
        "Odt", "Ods", "Odp", "Odg", "Odc", "Odf", "Odi", "Odm", "Oth", "Odb",
    }
)

#: Variants the runtime ``litchi_py.FileFormat`` exposes: every core variant
#: (including ``Odb``, which the bindings used to map to ``Doc``; drift D1).
RUNTIME_FORMAT_NAMES = CORE_FORMAT_NAMES

#: API the README's "API Reference" lists that the module does not have.
#: Empty since the unimplemented Worksheet API was removed from the README
#: (drift D5).
KNOWN_README_ONLY_API: FrozenSet[Tuple[str, str]] = frozenset()

# ---------------------------------------------------------------------------
# Fixtures and processes
# ---------------------------------------------------------------------------


@cache
def rust_checklists(target: str) -> Dict[str, str]:
    """Read the Rust mirror inputs, generating them in scratch on a fresh checkout."""
    outputs = {
        "crud_matrix": ("crud-checklist.tsv", "crud-transactions.tsv"),
        "corpus_fidelity": ("fidelity.tsv",),
    }[target]
    configured = os.environ.get("LITCHI_REPORT_DIR")
    if configured and all((Path(configured) / name).is_file() for name in outputs):
        return {name: (Path(configured) / name).read_text(encoding="utf-8") for name in outputs}
    with tempfile.TemporaryDirectory(prefix="litchi-mirror-") as directory:
        subprocess.run(
            ["cargo", "test", "-p", "litchi-ops", "--all-features", "--test", target],
            cwd=REPO_ROOT, env={**os.environ, "LITCHI_REPORT_DIR": directory}, check=True,
        )
        return {name: (Path(directory) / name).read_text(encoding="utf-8") for name in outputs}


def fixture(relative: str) -> str:
    """Return the absolute path of a test-data fixture, failing loudly if absent."""
    path = TEST_DATA / relative
    if not path.is_file():
        raise AssertionError(
            f"fixture missing: {path} (set LITCHI_TEST_DATA, or check out test-data/)"
        )
    return str(path)


def read_fixture(relative: str) -> bytes:
    with open(fixture(relative), "rb") as handle:
        return handle.read()


def golden(relative: str) -> JsonValue:
    """Load a Rust golden JSON file under ``GOLDEN_DIR`` (member order kept)."""
    path = GOLDEN_DIR / relative
    if not path.is_file():
        raise AssertionError(f"golden file missing: {path}")
    with open(path, encoding="utf-8") as handle:
        loaded: JsonValue = json.load(handle)
        return loaded


def copy_fixture(relative: str, directory: str, name: Optional[str] = None) -> str:
    """Copy a fixture into ``directory`` (a temporary directory) and return the copy."""
    source = fixture(relative)
    target = os.path.join(directory, name or os.path.basename(source))
    shutil.copyfile(source, target)
    return target


def module_dir() -> str:
    """Directory that holds the imported extension (the staged copy, not its target)."""
    return os.path.dirname(os.path.dirname(os.path.abspath(L.__file__)))


def run_isolated(code: str, timeout: float = 120.0) -> "subprocess.CompletedProcess[str]":
    """Run ``code`` in a fresh interpreter that imports the same litchi_py.

    Used for behaviour that panics inside the extension. A dev build turns the
    panic into ``pyo3_runtime.PanicException`` (a ``BaseException``), while a
    release build (``panic = "abort"`` in the workspace profile) terminates the
    interpreter, so such code must never run inside the test process.
    """
    env = dict(os.environ)
    env["PYTHONPATH"] = os.pathsep.join(
        part for part in (module_dir(), env.get("PYTHONPATH", "")) if part
    )
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    env["RUST_BACKTRACE"] = "0"
    return subprocess.run(
        [sys.executable, "-c", code],
        capture_output=True,
        text=True,
        timeout=timeout,
        env=env,
    )


def modify_in_place(path: str) -> None:
    """Change a file without replacing its inode: append one byte, bump mtime.

    The positional file source fingerprints device, inode, length and mtime on
    Unix (crates/litchi-core/src/source/file.rs). Changing the length makes the
    change visible regardless of the filesystem's timestamp granularity.
    """
    before = os.stat(path)
    with open(path, "ab") as handle:
        handle.write(b"\0")
    os.utime(path, ns=(before.st_atime_ns, before.st_mtime_ns + 2_000_000_000))


def replace_atomically(path: str, replacement: str) -> None:
    """Replace ``path`` by renaming a copy of ``replacement`` over it (new inode)."""
    staging = path + ".staging"
    shutil.copyfile(replacement, staging)
    os.replace(staging, path)


# ---------------------------------------------------------------------------
# Read helpers
# ---------------------------------------------------------------------------


def paragraph_texts(document: Document) -> List[str]:
    return [paragraph.text() for paragraph in document.paragraphs()]


def run_facts(paragraph: Paragraph) -> List[Tuple[str, Optional[bool], Optional[bool]]]:
    """(text, bold, italic) per run; ``underline`` is covered by drift tests."""
    return [(run.text(), run.bold(), run.italic()) for run in paragraph.runs()]


def table_grid(table: Table) -> List[List[str]]:
    return [[cell.text() for cell in row.cells()] for row in table.rows()]


def slide_texts(presentation: Presentation) -> List[str]:
    return [slide.text() for slide in presentation.slides()]


def text_lines(workbook: Workbook) -> List[str]:
    return workbook.text().split("\n")


# ---------------------------------------------------------------------------
# README
# ---------------------------------------------------------------------------


def readme_api_references(path: Path = README_PATH) -> set[Tuple[str, str]]:
    """``(owner, member)`` pairs listed in the usage documentation's "API
    Reference" section; empty when the documentation or the section is absent.

    ``owner`` is ``""`` for module-level functions.
    """
    if not path.is_file():
        return set()
    text = path.read_text(encoding="utf-8")
    if "## API Reference" not in text:
        return set()
    section = text.split("## API Reference", 1)[1].split("\n## ", 1)[0]
    return {
        (match.group(1) or "", match.group(2))
        for match in re.finditer(r"\*\*`(?:(\w+)\.)?(\w+)\(", section)
    }


def runtime_has(owner: str, member: str) -> bool:
    target: object = L if not owner else getattr(L, owner, None)
    return target is not None and hasattr(target, member)
