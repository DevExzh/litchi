"""Real results conform to their declared types.

The JSON-shaped results of the unified API are plain dicts and lists; their
types are the ``TypedDict``s and ``Literal`` aliases of ``litchi_py.types``
and ``litchi_py.vocabulary``. These tests walk real results, for every
format, against those declarations with ``_typecheck.violations``: the
schema of every ``FileFormat``, and for a sample of fixtures of every
extension the capability report, node views (with children), a query, every
view's JSON form, the metadata, the validation report and the dump. A key
the declaration lacks, a missing required key, a value of another type or a
text outside a ``Literal`` fails, with its location.
"""

from __future__ import annotations

import os
import unittest
from typing import Dict, List, Tuple

from _support import TEST_DATA, L, fixture
from _typecheck import violations
from litchi_py import File, FileFormat, LitchiError, ViewMode
from litchi_py.types import (
    AnnotatedView,
    BatchItem,
    Capabilities,
    Metadata,
    NodeView,
    OutlineView,
    Schema,
    StatsView,
    TextView,
    Validation,
)

#: Fixtures per extension the sweep opens: the first ones in path order
#: below this size, so the sample is stable and quick.
PER_EXTENSION = 20
MAX_BYTES = 600_000
EXTENSIONS = (
    "docx", "doc", "rtf", "odt", "odm", "oth", "pages",
    "xlsx", "xlsb", "xls", "ods", "numbers",
    "pptx", "ppt", "odp", "key",
    "odg", "odc", "odf", "odi", "odb",
)

#: The view mode and the type of its JSON form.
VIEW_TYPES: Tuple[Tuple[ViewMode, object], ...] = (
    (ViewMode.Text, TextView),
    (ViewMode.Annotated, AnnotatedView),
    (ViewMode.Outline, OutlineView),
    (ViewMode.Stats, StatsView),
)


def sample() -> Dict[str, List[str]]:
    """The fixtures of the sweep, by extension."""
    found: Dict[str, List[str]] = {extension: [] for extension in EXTENSIONS}
    for directory, subdirectories, names in sorted(os.walk(TEST_DATA)):
        subdirectories.sort()
        for name in sorted(names):
            extension = name.rsplit(".", 1)[-1].lower()
            chosen = found.get(extension)
            if chosen is None or len(chosen) >= PER_EXTENSION:
                continue
            path = os.path.join(directory, name)
            if os.path.getsize(path) <= MAX_BYTES:
                chosen.append(path)
    return found


def opened(path: str) -> File | None:
    """The fixture opened, or None for one Litchi refuses (a negative
    fixture); those are covered by the error tests."""
    try:
        return L.open(path)
    except LitchiError:
        return None


class ConformanceTests(unittest.TestCase):
    def assertConforms(self, value: object, tp: object, where: str) -> None:
        problems = violations(value, tp)
        self.assertEqual(problems[:20], [], f"{where}: {len(problems)} violations")

    def test_schema_of_every_format(self) -> None:
        for format in FileFormat:
            with self.subTest(format=format):
                self.assertConforms(L.schema(format), Schema, f"schema({format})")

    def test_capabilities_of_created_files(self) -> None:
        for format in FileFormat:
            try:
                file = L.create(format)
            except LitchiError:
                continue
            with self.subTest(format=format):
                self.assertConforms(file.capabilities(), Capabilities, f"create({format})")

    def test_pages_floating_table_exposes_its_page(self) -> None:
        file = L.open(fixture("iwork/pages/floating-table.pages"))
        self.assertConforms(file.capabilities(), Capabilities, "Pages drawing properties")
        table = file.get("/drawing[2]", 0)
        self.assertConforms(table, NodeView, "Pages floating table")
        self.assertEqual(table["format"]["page"], 1)
        self.assertEqual(table["format"]["name"], "TinyFloatingTable")
        self.assertEqual(file.query("drawing[type=table]", depth=0), [table])

    def test_results_of_every_extension(self) -> None:
        opened_any = 0
        for paths in sample().values():
            for path in paths:
                file = opened(path)
                if file is None:
                    continue
                opened_any += 1
                with self.subTest(fixture=os.path.relpath(path, TEST_DATA)):
                    self.check_file(file, path)
        self.assertGreater(opened_any, 50, "the sweep opened too few fixtures")

    def check_file(self, file: File, path: str) -> None:
        self.assertConforms(file.capabilities(), Capabilities, f"{path}: capabilities")
        if file.locked:
            return
        try:
            root = file.get("/", 2, max_nodes=2_000)
        except LitchiError:
            root = None
        if root is not None:
            self.assertConforms(root, NodeView, f"{path}: get('/')")
            kinds = {child["type"] for child in root["children"]}
            for kind in sorted(kinds)[:3]:
                try:
                    matches = file.query(kind, limit=5, depth=1)
                except LitchiError:
                    continue
                self.assertConforms(matches, List[NodeView], f"{path}: query({kind!r})")
        for mode, tp in VIEW_TYPES:
            try:
                view = file.view(mode, json=True)
            except LitchiError:
                continue
            self.assertConforms(view, tp, f"{path}: view({mode}, json=True)")
        try:
            metadata = file.metadata()
        except LitchiError:
            metadata = None
        if metadata is not None:
            self.assertConforms(metadata, Metadata, f"{path}: metadata()")
        try:
            validation = file.validate()
        except LitchiError:
            validation = None
        if validation is not None:
            self.assertConforms(validation, Validation, f"{path}: validate()")
        try:
            dump = file.dump()
        except LitchiError:
            dump = None
        if dump is not None:
            self.assertConforms(dump, List[BatchItem], f"{path}: dump()")


if __name__ == "__main__":
    unittest.main()
