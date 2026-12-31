#!/usr/bin/env python3
"""Generate litchi_py's element and property vocabulary from Litchi's registry.

The registry is what ``litchi_py.schema(format)`` returns for every
``FileFormat``: the static property tables of ``litchi-ops``. This script
writes

* ``python/litchi_py/vocabulary.py``: the ``ElementKind`` enum, the
  ``ElementKindName`` and ``PropertyKey`` literal types, and one
  ``TypedDict`` per element kind (``ParagraphProps``, ...) whose keys are the
  properties ``add`` accepts for that kind in any format, each typed by its
  registry value type; and
* the ``add`` overloads of ``File`` and ``Edit`` between the GENERATED
  markers of ``python/litchi_py/_native.pyi``, one per element kind that some
  format can add, tying the kind to its props type.

Run it with the built package importable (``tests/run_tests.sh`` stages it;
or after ``maturin develop``)::

    python crates/pyo3-litchi/scripts/generate_vocabulary.py          # write
    python crates/pyo3-litchi/scripts/generate_vocabulary.py --check  # verify

``tests/test_vocabulary_sync.py`` runs the check, so the committed files fail
the suite as soon as the registry and the vocabulary diverge.
"""

from __future__ import annotations

import argparse
import json
import keyword
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import TYPE_CHECKING, Dict, Iterable, List, Mapping, Set, Tuple

if TYPE_CHECKING:
    # Only for the type checkers: at run time the package's own types module
    # may not import while the vocabulary it reads is being regenerated.
    from litchi_py.types import Schema, SchemaProperty

CRATE_DIR = Path(__file__).resolve().parent.parent
PACKAGE_DIR = CRATE_DIR / "python" / "litchi_py"
VOCABULARY = PACKAGE_DIR / "vocabulary.py"
NATIVE_STUB = PACKAGE_DIR / "_native.pyi"

#: The Python type of each registry value type, for one property value.
SCALAR_TYPES: Mapping[str, Tuple[str, ...]] = {
    "string": ("str",),
    "bool": ("bool",),
    "int": ("int",),
    "number": ("int", "float"),
    "scalar": ("bool", "int", "float", "str"),
    "length": ("int", "float", "str", "Length"),
    "font-size": ("int", "float", "str", "Length"),
    "color": ("str", "RGBColor"),
    "list": ("str", "Sequence[str]"),
}

#: The order types are written in, so the output is stable.
TYPE_ORDER = ("bool", "int", "float", "str", "Length", "RGBColor", "Sequence[str]")


@dataclass
class PropertyType:
    """The union of one key's value types across formats."""

    atoms: Set[str] = field(default_factory=set[str])
    tokens: Set[str] = field(default_factory=set[str])

    def add(self, spec: SchemaProperty) -> None:
        kind = spec.get("writeType", spec["type"])
        if kind == "enum":
            if "values" in spec and spec["values"]:
                self.tokens.update(spec["values"])
                if "valueAliases" in spec:
                    self.tokens.update(spec["valueAliases"])
            else:
                self.atoms.add("str")
            return
        if not isinstance(kind, str) or kind not in SCALAR_TYPES:
            raise SystemExit(f"generate_vocabulary: unknown registry value type {kind!r}")
        self.atoms.update(SCALAR_TYPES[kind])

    def render(self) -> str:
        parts = [atom for atom in TYPE_ORDER if atom in self.atoms]
        if self.tokens and "str" not in self.atoms:
            literal = ", ".join(json.dumps(token) for token in sorted(self.tokens))
            parts.append(f"Literal[{literal}]")
        if not parts:
            raise SystemExit("generate_vocabulary: a property has no value type")
        return parts[0] if len(parts) == 1 else f"Union[{', '.join(parts)}]"


# An XLS worksheet has 256 columns.
FILTER_COLUMNS = 256


@dataclass
class Registry:
    """What the generator reads from every format's schema."""

    kinds: Set[str] = field(default_factory=set[str])
    aliases: Set[str] = field(default_factory=set[str])
    keys: Set[str] = field(default_factory=set[str])
    addable: Dict[str, Dict[str, PropertyType]] = field(default_factory=dict[str, Dict[str, PropertyType]])
    add_kinds: Set[str] = field(default_factory=set[str])
    # Keep shared border and highlight literals intact. Formats with different
    # value types for these properties get their own add dictionaries.
    format_props: Dict[Tuple[str, str], Dict[str, PropertyType]] = field(
        default_factory=dict[Tuple[str, str], Dict[str, PropertyType]]
    )
    odf_text: Dict[str, Dict[str, PropertyType]] = field(default_factory=dict[str, Dict[str, PropertyType]])


def collect(schemas: Iterable[Schema]) -> Registry:
    """Fold every format's schema into one registry."""
    registry = Registry()
    for schema in schemas:
        if "setKeywords" in schema:
            registry.keys.update(schema["setKeywords"]["keywords"])
        for element in schema["elements"]:
            kind = element["element"]
            registry.kinds.add(kind)
            if "elementAliases" in element:
                registry.aliases.update(element["elementAliases"])
            for child in element["children"] if "children" in element else []:
                registry.kinds.add(child["element"])
            if "parent" in element:
                parent = element["parent"]
                registry.kinds.update([parent] if isinstance(parent, str) else parent)
            if element["operations"]["add"]:
                registry.add_kinds.add(kind)
            props = registry.addable.setdefault(kind, {})
            pair = (schema["format"], kind)
            for key, spec in element["properties"].items():
                names: List[str] = [key, *(spec["aliases"] if "aliases" in spec else [])]
                if (kind, key) == ("autofilter", "criteria0"):
                    # The registry names this family by its first member. Reads and
                    # dumps use one key per column of the filtered range.
                    names += [f"criteria{column}" for column in range(1, FILTER_COLUMNS)]
                registry.keys.update(names)
                if spec["add"]:
                    for name in names:
                        # DOC keeps its text-typed lineRule key for compatibility
                        # and accepts exactly the published DOCX literals.
                        if pair == ("doc", "paragraph") and name == "lineRule":
                            continue
                        if pair in (("docx", "cell"), ("pptx", "run"), ("rtf", "run"), ("rtf", "paragraph")):
                            specific = registry.format_props.setdefault(pair, {})
                            specific.setdefault(name, PropertyType()).add(spec)
                            if name == ("border.all" if kind == "cell" else "highlight"):
                                continue
                        if (
                            schema["format"] in ("odt", "odm", "oth", "odp") and kind in ("paragraph", "run")
                        ) or (schema["format"] in ("odt", "odm", "oth") and kind in ("style", "cell")):
                            odf = registry.odf_text.setdefault(kind, {})
                            odf.setdefault(name, PropertyType()).add(spec)
                            # Writer cells use ODF border strings and value types.
                            # Keep the spreadsheet literals in the shared dictionary.
                            if kind == "cell" or name in ("highlight", "underline"):
                                continue
                        prop = props.setdefault(name, PropertyType())
                        if kind == "cell" and name == "type" and schema["format"] in ("xls", "xlsx", "xlsb", "ods"):
                            # A cell also reports storage kinds. The range entry
                            # lists the accepted input tokens and short spellings.
                            ranges = next(e for e in schema["elements"] if e["element"] == "range")
                            prop.add(ranges["properties"]["type"])
                            # Keep the published Excel literals. ODS has additional
                            # read-only types such as Currency and Percentage.
                            if schema["format"] == "ods":
                                continue
                        prop.add(spec)
                        # A plain DOC run fill still takes RGBColor alongside
                        # the string form for a pattern and its two colors.
                        if pair == ("doc", "run") and name == "shading":
                            prop.atoms.add("RGBColor")
    return registry


def member_name(kind: str) -> str:
    """The ``ElementKind`` member of an element name: ``abstractNum`` is
    ``AbstractNum``."""
    name = kind[:1].upper() + kind[1:]
    if not name.isidentifier() or keyword.iskeyword(name):
        raise SystemExit(f"generate_vocabulary: {kind!r} is no Python identifier")
    return name


def props_name(kind: str) -> str:
    return f"{member_name(kind)}Props"


def literal_block(name: str, values: Iterable[str], doc: str) -> List[str]:
    lines = [f"{name}: TypeAlias = Literal["]
    lines += [f"    {json.dumps(value)}," for value in sorted(values)]
    lines += ["]", f'"""{doc}"""', ""]
    return lines


HEADER = '''"""The element kinds and property keys of every format, from Litchi's registry.

GENERATED by ``crates/pyo3-litchi/scripts/generate_vocabulary.py`` from
``litchi_py.schema(format)`` for every ``FileFormat``; do not edit by hand.
``tests/test_vocabulary_sync.py`` fails when the registry and this file
diverge.

``ElementKind`` names every element kind; ``ElementKindName`` is the same set
as the ``type`` text of node views. ``PropertyKey`` is every property key and
alias of every element, and the find/replace keywords of ``set``. Each
``<Kind>Props`` ``TypedDict`` holds the properties ``File.add`` accepts for
that kind in some format, each typed by its registry value type
(enumerations as ``Literal`` of their values and value aliases); ``add`` is
overloaded on the kind, so a key another kind owns is a type error.
"""

from __future__ import annotations

import enum
from typing import Literal, Union{sequence}

from typing_extensions import TypeAlias, TypedDict

from ._native import Length, RGBColor

'''


def render_vocabulary(registry: Registry) -> str:
    uses_sequence = any(
        "Sequence[str]" in prop.atoms for props in registry.addable.values() for prop in props.values()
    )
    header = HEADER.replace("{sequence}", ", Sequence" if uses_sequence else "")
    lines = [header.rstrip("\n"), "", "", "class ElementKind(enum.Enum):"]
    lines.append('    """An element kind: the ``type`` of a node view and the kind ``add``')
    lines.append('    creates. The value is the registry\'s element name."""')
    lines.append("")
    for kind in sorted(registry.kinds, key=member_name):
        lines.append(f"    {member_name(kind)} = {json.dumps(kind)}")
    lines += ["", ""]
    lines += literal_block(
        "ElementKindName", registry.kinds, "An element kind's name: ``ElementKind``'s values."
    )
    lines += literal_block(
        "NodeKindName",
        registry.kinds | registry.aliases,
        "The ``type`` of a node view: an element kind's name, or one of the\n"
        "element aliases some readers report as a node's kind.",
    )
    lines += literal_block(
        "PropertyKey", registry.keys, "A property key or alias any element of any format has."
    )
    lines += ["__all__ = [", '    "ElementKind",', '    "ElementKindName",', '    "NodeKindName",']
    lines += ['    "PropertyKey",']
    lines += [f'    "{props_name(kind)}",' for kind in sorted(registry.kinds, key=member_name)]
    for fmt, kind in sorted(registry.format_props):
        lines.append(f'    "{fmt.capitalize()}{props_name(kind)}",')
    lines += [f'    "Odf{props_name(kind)}",' for kind in sorted(registry.odf_text)]
    lines += ["]", ""]
    definitions = [
        (props_name(kind), registry.addable.get(kind, {}), f"ElementKind.{member_name(kind)}")
        for kind in sorted(registry.kinds, key=member_name)
    ]
    for (fmt, kind), specific in sorted(registry.format_props.items()):
        definitions.append((
            f"{fmt.capitalize()}{props_name(kind)}", specific, f"ElementKind.{member_name(kind)} in {fmt.upper()}"
        ))
    for kind, props in sorted(registry.odf_text.items()):
        formats = "ODT, ODM, OTH and ODP" if kind == "paragraph" else "ODT, ODM and OTH"
        definitions.append((f"Odf{props_name(kind)}", props, f"ElementKind.{member_name(kind)} in {formats}"))
    for name, props, description in definitions:
        if props:
            lines.append(f"{name} = TypedDict(")
            lines.append(f"    {json.dumps(name)},")
            lines.append("    {")
            for key in sorted(props):
                lines.append(f"        {json.dumps(key)}: {props[key].render()},")
            lines.append("    },")
            lines.append("    total=False,")
            lines.append(")")
        else:
            lines.append(f"{name} = TypedDict({json.dumps(name)}, {{}}, total=False)")
        lines.append(f'"""The properties ``add`` takes for ``{description}``."""')
        lines.append("")
    return "\n".join(lines)


def render_overloads(registry: Registry, owner: str) -> List[str]:
    returns = "Tuple[File, Path]" if owner == "File" else "Path"
    lines: List[str] = []
    lines += [
        "    @overload",
        "    def add(",
        "        self,",
        "        parent: PathArg,",
        "        type: None = None,",
        "        props: Optional[Props] = None,",
        "        *,",
        "        from_: PathArg,",
        "        index: Optional[int] = None,",
        "        after: Optional[PathArg] = None,",
        "        before: Optional[PathArg] = None,",
        f"    ) -> {returns}: ...",
    ]
    kinds = sorted(registry.add_kinds, key=member_name)
    for index, kind in enumerate(kinds):
        variants = [f"_v.{props_name(kind)}"]
        for fmt, element in sorted(registry.format_props):
            if element == kind:
                variants.append(f"_v.{fmt.capitalize()}{props_name(kind)}")
        if kind in registry.odf_text:
            variants.append(f"_v.Odf{props_name(kind)}")
        props = variants[0] if len(variants) == 1 else f"Union[{', '.join(variants)}]"
        lines += [
            "    @overload",
            "    def add(",
            "        self,",
            "        parent: PathArg,",
            f"        type: Literal[ElementKind.{member_name(kind)}],",
            f"        props: Optional[{props}] = None,",
            "        *,",
            "        from_: None = None,",
            "        index: Optional[int] = None,",
            "        after: Optional[PathArg] = None,",
            "        before: Optional[PathArg] = None,",
        ]
        if index < len(kinds) - 1:
            lines.append(f"    ) -> {returns}: ...")
            continue
        lines.append(f"    ) -> {returns}:")
        if owner == "File":
            lines += [
                '        """Add an element of kind ``type`` under ``parent``; return the new',
                "        File and the new element's canonical path.",
                "",
                "        ``props`` is the kind's own ``TypedDict`` from",
                "        ``litchi_py.vocabulary``. Without ``index``, ``after`` or ``before``",
                "        (at most one), the element is added after the parent's last child.",
                "",
                "        Raises:",
                "            As ``set``",
                '        """',
            ]
        else:
            lines.append('        """Run what is staged, then add an element; return its path."""')
        lines.append("        ...")
    return lines


def splice(text: str, owner: str, block: List[str]) -> str:
    begin = f"    # BEGIN GENERATED {owner}.add\n"
    end = f"    # END GENERATED {owner}.add\n"
    head, rest = text.split(begin, 1)
    _, tail = rest.split(end, 1)
    body = "".join(f"{line}\n" if line else "\n" for line in block)
    return head + begin + body + end + tail


def render(schemas: Iterable[Schema], stub: str) -> Tuple[str, str]:
    """The vocabulary module and the stub with its overloads, for ``schemas``."""
    registry = collect(schemas)
    stub = splice(stub, "File", render_overloads(registry, "File"))
    stub = splice(stub, "Edit", render_overloads(registry, "Edit"))
    return render_vocabulary(registry), stub


def runtime_schemas() -> List[Schema]:
    import litchi_py

    return [litchi_py.schema(format) for format in litchi_py.FileFormat]


def main(argv: List[str]) -> int:
    parser = argparse.ArgumentParser(description="Generate litchi_py's vocabulary.")
    parser.add_argument("--check", action="store_true", help="fail if the files are stale")
    args = parser.parse_args(argv)
    vocabulary, stub = render(runtime_schemas(), NATIVE_STUB.read_text(encoding="utf-8"))
    stale = [
        path
        for path, text in ((VOCABULARY, vocabulary), (NATIVE_STUB, stub))
        if path.read_text(encoding="utf-8") != text
    ]
    if args.check:
        for path in stale:
            print(f"{path} is stale; run {Path(__file__).name}", file=sys.stderr)
        return 1 if stale else 0
    VOCABULARY.write_text(vocabulary, encoding="utf-8")
    NATIVE_STUB.write_text(stub, encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
