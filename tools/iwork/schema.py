"""Index proto2 declarations and join field-level notes by name *and* tag."""

from __future__ import annotations

import json
import re
import subprocess
import tempfile
from dataclasses import asdict, dataclass, field, fields
from importlib.resources import files
from pathlib import Path

from .properties import annotate_properties
from .registry import APPLICATIONS, lookup, registered

ROOT = Path(__file__).resolve().parents[2]
PROTOS = ROOT / "crates/litchi-iwa-protos/src/protos"
GUIDE = ROOT / "docs/iwork"
FUNCTION_MAP = ROOT / "crates/litchi-numbers-wire/src/function_map.rs"

# Wire kinds of single (unpacked) elements.
FIXED32 = {"float", "fixed32", "sfixed32"}
FIXED64 = {"double", "fixed64", "sfixed64"}
SIZED = {"message", "string", "bytes"}
WIRE_NAMES = {0: "varint", 1: "64-bit", 2: "length-delimited", 5: "32-bit"}


def key_bytes(tag: int, wire: int) -> str:
    """Canonical protobuf key in byte order, without the length or value."""
    number = tag << 3 | wire
    result = bytearray()
    while number >= 128:
        result.append(128 | (number & 127))
        number >>= 7
    result.append(number)
    return result.hex(" ")


@dataclass
class Field:
    name: str
    number: int
    type: str
    kind: str
    label: str
    source: str
    packed: bool
    default: str | None
    deprecated: bool
    extension: str | None
    basis: str = "Declaration"
    meaning: str = ""
    chapter: str = ""
    related: list[str] = field(default_factory=list)

    @property
    def wire(self) -> int:
        if self.kind in FIXED32:
            return 5
        if self.kind in FIXED64:
            return 1
        if self.kind in SIZED:
            return 2
        return 0

    @property
    def packable(self) -> bool:
        return self.label == "repeated" and self.kind not in SIZED

    def describe(self) -> dict:
        wire = 2 if self.packed else self.wire
        item = {
            **asdict(self),
            "wire": wire,
            "element_wire": self.wire,
            "key_hex": key_bytes(self.number, wire),
        }
        if self.packable:
            item["alternate_key_hex"] = key_bytes(
                self.number, self.wire if self.packed else 2
            )
        if not self.related:
            item.pop("related")
        return item


@dataclass
class Message:
    source: str
    fields: dict[int, Field] = field(default_factory=dict)
    extensions: list[tuple[int, int]] = field(default_factory=list)
    ids: list[int] = field(default_factory=list)


@dataclass
class Enum:
    source: str
    values: list[tuple[int, str]]


def compile_descriptors():
    """Compile only repository sources. No generated Python modules are needed."""
    from google.protobuf import descriptor_pb2

    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "iwork.pb"
        names = sorted(p.name for p in PROTOS.glob("*.proto"))
        command = [
            "protoc",
            "-I.",
            "--include_source_info",
            f"--descriptor_set_out={out}",
            *names,
        ]
        proc = subprocess.run(
            command, cwd=PROTOS, capture_output=True, text=True, check=False
        )
        if proc.returncode:
            raise ValueError(
                proc.stderr.strip() or "protoc could not compile the schemas"
            )
        return descriptor_pb2.FileDescriptorSet.FromString(out.read_bytes())


def function_names() -> dict[int, str]:
    """Read the same token registry used by the Numbers formula reader."""
    source = FUNCTION_MAP.read_text(encoding="utf-8")
    table = source.split("pub static FORMULA_FUNCTIONS:", 1)[-1]
    entries = table.partition("= &[")[2].partition("];")[0]
    result = {}
    for item in entries.splitlines():
        if not item.strip():
            continue
        match = re.fullmatch(r'\s*\((\d+)u32,\s*"([A-Za-z0-9._]+)"\),\s*', item)
        if not match or int(match[1]) in result:
            raise ValueError(
                f"unrecognized or duplicate function entry in {FUNCTION_MAP.name}"
            )
        result[int(match[1])] = match[2]
    if not result:
        raise ValueError(f"missing function registry in {FUNCTION_MAP.name}")
    return result


class Schema:
    def __init__(self, functions: dict[int, str] | None = None):
        self.messages: dict[str, Message] = {}
        self.enums: dict[str, Enum] = {}
        self.functions = function_names() if functions is None else functions

    @classmethod
    def from_catalog(cls, catalog: dict) -> Schema:
        """Restore the lookup tables from the same data used by the HTML view."""
        result = cls(dict(catalog["functions"]))
        keys = {item.name for item in fields(Field)}
        for spec in catalog["types"]:
            name = spec["name"]
            if spec["kind"] == "enum":
                result.enums[name] = Enum(
                    spec["source"], [(n, symbol) for n, symbol in spec["values"]]
                )
                continue
            message = Message(
                spec["source"],
                extensions=[(a, b) for a, b in spec["extensions"]],
                ids=spec["ids"],
            )
            for entry in spec["fields"]:
                item = Field(**{k: v for k, v in entry.items() if k in keys})
                message.fields[item.number] = item
            result.messages[name] = message
        return result

    @classmethod
    def load(cls, catalog: dict | None = None) -> Schema:
        if catalog is not None:
            return cls.from_catalog(catalog)
        return cls.from_descriptors(compile_descriptors())

    @classmethod
    def from_descriptors(cls, descriptors) -> Schema:
        result = cls()
        # Extensions can appear in a different file or scope from their target.
        extensions = []
        for file in descriptors.file:
            locations = {
                tuple(loc.path): loc.span[0] + 1
                for loc in file.source_code_info.location
                if loc.span
            }

            def source(path, name=file.name, positions=locations):
                return f"{name}:{positions[path]}"

            def add_field(scope, item, path, *, extend=False):
                kind = item.Type.Name(item.type).removeprefix("TYPE_").lower()
                name = item.type_name.lstrip(".") or kind
                label = item.Label.Name(item.label).removeprefix("LABEL_").lower()
                default = item.default_value if item.HasField("default_value") else None
                value = Field(
                    item.name,
                    item.number,
                    name,
                    kind,
                    label,
                    source(path),
                    item.options.packed,
                    default,
                    item.options.deprecated,
                    f"{scope}.{item.name}" if extend else None,
                )
                if extend:
                    extensions.append((item.extendee.lstrip("."), value))
                else:
                    result.messages[scope].fields[item.number] = value

            def walk(scope, node, path=()):
                for i, entry in enumerate(node.enum_type):
                    key = f"{scope}.{entry.name}"
                    result.enums[key] = Enum(
                        source((*path, node.ENUM_TYPE_FIELD_NUMBER, i)),
                        [(v.number, v.name) for v in entry.value],
                    )
                for i, entry in enumerate(node.extension):
                    add_field(
                        scope,
                        entry,
                        (*path, node.EXTENSION_FIELD_NUMBER, i),
                        extend=True,
                    )
                children = node.nested_type if path else node.message_type
                tag = (
                    node.NESTED_TYPE_FIELD_NUMBER
                    if path
                    else node.MESSAGE_TYPE_FIELD_NUMBER
                )
                for i, entry in enumerate(children):
                    key = f"{scope}.{entry.name}"
                    loc = (*path, tag, i)
                    result.messages[key] = Message(
                        source(loc),
                        extensions=[
                            (r.start, r.end - 1) for r in entry.extension_range
                        ],
                    )
                    for j, item in enumerate(entry.field):
                        add_field(key, item, (*loc, entry.FIELD_FIELD_NUMBER, j))
                    walk(key, entry, loc)

            walk(file.package, file)

        for target, item in extensions:
            if target == "google.protobuf.FieldOptions":
                result.messages.setdefault(
                    target, Message("google/protobuf/descriptor.proto")
                )
            message = result.messages[target]
            if item.number in message.fields:
                raise ValueError(f"duplicate extension {target}#{item.number}")
            message.fields[item.number] = item
        for key, message in result.messages.items():
            message.fields = dict(sorted(message.fields.items()))
            for item in message.fields.values():
                if item.kind == "message" and item.type not in result.messages:
                    raise ValueError(f"unknown message {item.type} in {key}")
                if item.kind == "enum" and item.type not in result.enums:
                    raise ValueError(f"unknown enum {item.type} in {key}")
        for number, name in registered():
            if name not in result.messages:
                raise ValueError(f"unknown archive type {number} ({name})")
            result.messages[name].ids.append(number)
        for page in sorted(GUIDE.glob("*.md")):
            result.annotate(page)
        annotate_properties(result.messages)
        return result

    def annotate(self, page: Path) -> None:
        """Each field row belongs to exactly one reference chapter."""
        for line, row in enumerate(page.read_text(encoding="utf-8").splitlines(), 1):
            if not row.startswith("| `") or not re.match(r"^\| `[\w.]+#\d+", row):
                continue
            match = re.fullmatch(
                r"\| `([\w.]+)#(\d+)` \| `(\w+)` \| (Layout|Native) \| ([^|]+) \|", row
            )
            if match:
                name, number, field_name, basis, meaning = match.groups()
                message = self.messages.get(name)
                item = message and message.fields.get(int(number))
                if item and item.name == field_name and not item.meaning:
                    item.basis, item.meaning = basis, meaning
                    item.chapter = page.stem
                    continue
            raise ValueError(f"{page}:{line}: invalid or duplicate field row {row}")

    def resolve(self, value: str, app: str | None = None) -> str:
        name = value.lstrip(".")
        if value.isdecimal() and app is not None:
            name = lookup(int(value), app)
        elif value.isdecimal():
            names = [name for number, name in registered() if number == int(value)]
            if len(names) > 1:
                raise ValueError("ambiguous type ID, choose " + " or ".join(names))
            name = names[0] if names else None
        if name not in self.messages and name not in self.enums:
            raise ValueError(f"unknown schema name or type ID {value!r}")
        return name

    def describe(self, name: str) -> dict:
        if name in self.enums:
            return {"name": name, "kind": "enum", **asdict(self.enums[name])}
        message = self.messages[name]
        return {
            "name": name,
            "kind": "message",
            "source": message.source,
            "ids": message.ids,
            "extensions": message.extensions,
            "registries": [
                {
                    "id": number,
                    "apps": [
                        app for app in APPLICATIONS if lookup(number, app) == name
                    ],
                }
                for number in message.ids
            ],
            "fields": [item.describe() for item in message.fields.values()],
        }

    def names(self) -> list[str]:
        return sorted(self.messages.keys() | self.enums.keys())

    def search(self, text: str):
        needle = text.strip().casefold()
        address = re.fullmatch(r"\.?([\w.]+)#(\d+)", needle)
        if address:
            owner, number = address.groups()
            for name, message in self.messages.items():
                if name.casefold() == owner:
                    item = message.fields.get(int(number))
                    if item:
                        yield f"{name}#{item.number} {item.name} ({item.type})"
                    break
            return
        for number, symbol in self.functions.items():
            if needle in symbol.casefold() or needle == str(number):
                yield f"Formula function {number} {symbol}"
        for name in self.names():
            prefix = name.casefold()
            if needle in prefix:
                yield name
            elif name in self.enums:
                for number, symbol in self.enums[name].values:
                    if needle in symbol.casefold():
                        yield f"{name}.{symbol} = {number}"
            else:
                for item in self.messages[name].fields.values():
                    text = f"{name}.{item.name} {item.type} {item.extension or ''} {item.meaning}"
                    if needle in text.casefold():
                        yield f"{name}#{item.number} {item.name} ({item.type})"

    def catalog(self, examples=None) -> dict:
        from markdown import markdown

        # Only repository chapters supply HTML. Field examples are plain data.
        chapters = {}
        for page in sorted(GUIDE.glob("*.md")):
            source = page.read_text(encoding="utf-8")
            title = source.splitlines()[0].removeprefix("# ")
            body = markdown(source, extensions=["tables", "fenced_code", "toc"])
            chapters[page.stem] = {"title": title, "body": body}
        return {
            "types": [self.describe(n) for n in self.names()],
            "chapters": chapters,
            "functions": list(self.functions.items()),
            "examples": examples or {},
        }

    def html(self, examples=None) -> str:
        return render_html(self.catalog(examples))


def render_html(content: dict) -> str:
    data = json.dumps(content, ensure_ascii=False, separators=(",", ":")).replace(
        "<", r"\u003c"
    )
    template = files(__package__).joinpath("reference.html").read_text(encoding="utf-8")
    return template.replace("<!-- iwork-schema -->", data)
