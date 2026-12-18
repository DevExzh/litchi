"""Package the inspector and its reference for machines with only Python."""

from __future__ import annotations

import argparse
import io
import json
import sys
import zipfile
from pathlib import Path

from .examples import native_examples
from .registry import ROOT_TYPES
from .schema import ROOT, Schema

# Include only the inspector's sources. No local files or fixture bodies.
MODULES = (
    "__init__",
    "__main__",
    "archive",
    "blocks",
    "cells",
    "charts",
    "dependencies",
    "diagnostics",
    "examples",
    "headers",
    "inventory",
    "links",
    "lists",
    "merges",
    "observations",
    "owners",
    "properties",
    "registry",
    "schema",
    "wire",
)

ENTRY = """import json
from importlib.resources import files

from tools.iwork.__main__ import main

catalog = files("tools.iwork").joinpath("catalog.json")
raise SystemExit(main(catalog=json.loads(catalog.read_bytes())))
"""


def build(catalog: dict) -> bytes:
    """Write a Python zip application with stable names, modes and timestamps."""
    folder = Path(__file__).parent
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, "w") as app:

        def add(name, data):
            info = zipfile.ZipInfo(name)
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            app.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)

        add("__main__.py", ENTRY)
        add("LICENSE", (ROOT / "LICENSE").read_bytes())
        add("tools/__init__.py", b"")
        add("tools/gen_keynote_reference_schema.py", f"ROOT_TYPES = {ROOT_TYPES!r}\n")
        for module in MODULES:
            name = f"{module}.py"
            add(f"tools/iwork/{name}", (folder / name).read_bytes())
        add("tools/iwork/reference.html", (folder / "reference.html").read_bytes())
        add(
            "tools/iwork/catalog.json",
            json.dumps(catalog, ensure_ascii=False, separators=(",", ":")),
        )
    return stream.getvalue()


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path, help="new .pyz file")
    parser.add_argument(
        "--examples", action="store_true", help="include the native field index"
    )
    args = parser.parse_args(argv)
    try:
        schema = Schema.load()
        examples = native_examples(schema) if args.examples else None
        data = build(schema.catalog(examples))
        with args.output.open("xb") as stream:
            stream.write(data)
    except (ImportError, OSError, RuntimeError, ValueError, zipfile.BadZipFile) as exc:
        print(f"iwork: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
