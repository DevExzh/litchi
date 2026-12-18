"""Locate examples in the repository's native packages and detached objects."""

from __future__ import annotations

import shlex

from .archive import application, read
from .inventory import MALFORMED, Inventory
from .schema import ROOT

# These are Litchi outputs, unlike the copies re-saved by the applications.
SOURCE_BUILT = frozenset(
    {
        "keynote/multi-slide.key",
        "numbers/chart-font-size-two-sheet.numbers",
        "pages/source-built-hidden-axes-before.pages",
        "pages/source-built-hidden-axes-legacy.pages",
        "pages/source-built-table-stylesheet-before.pages",
    }
)


def native_files(root):
    if root.is_symlink():
        raise ValueError(f"expected the fixture directory at {root}")
    for family in ("numbers", "pages", "keynote", "directory"):
        folder = root / family
        if folder.is_symlink():
            raise ValueError(f"expected a fixture directory at {folder}")
        for path in sorted(folder.rglob("*")):
            app = None
            if (
                path.suffix == ".iwa"
                and path.parent == folder
                and family != "directory"
            ):
                # Detached objects have no document root to identify the app.
                app = family
            elif path.suffix not in (".pages", ".numbers", ".key"):
                continue
            if path.relative_to(root).as_posix() not in SOURCE_BUILT:
                yield path, app


def native_examples(schema):
    """Index the first occurrence of each native field in the included examples."""
    sources = []
    catalog = Inventory(schema, collect_examples=True, observations=True)
    for path, app in native_files(ROOT / "test-data/iwork"):
        records = list(read(path))
        app = app or application(records)
        if app is None:
            raise ValueError(f"cannot identify the application for {path.name}")
        catalog.add(records, app)
        sources.append((path.relative_to(ROOT).as_posix(), app))
        del records
    if not sources:
        raise ValueError("no example files under test-data/iwork")
    for row in catalog.rows():
        if row.get("reason") in MALFORMED:
            source = sources[row["first"]["source"] - 1][0]
            raise ValueError(f"incompatible field in {source} {row}")
    examples = {}
    for (owner, tag), first in catalog.field_examples.items():
        source, app = sources[first["source"] - 1]
        field = schema.messages[owner].fields[tag]
        command = ["python3", "-m", "tools.iwork", "inspect", source, "--app", app]
        if first["object"] is not None:
            command.extend(["--object", str(first["object"])])
        if first["header"]:
            command.append("--header")
        command.extend(["--depth", "32", "--find", f".{field.name}#{tag}["])
        examples[f"{owner}#{tag}"] = {
            **first,
            "observations": catalog.observations.describe(schema, owner, tag),
            "source": source,
            "command": shlex.join(command),
        }
    return examples
