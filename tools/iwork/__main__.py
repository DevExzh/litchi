"""Search iWork schemas, examine archived fields and compare native saves."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
import zipfile
import zlib
from collections import Counter
from dataclasses import asdict
from pathlib import Path

from .archive import Record, application, read
from .cells import cells, tile_map, unpack_cell
from .charts import chart_fonts, describe_font
from .dependencies import dependencies, describe_dependency
from .diagnostics import describe_diagnostic, table_diagnostics
from .examples import native_examples
from .headers import header_names
from .inventory import MALFORMED, Inventory, describe_row
from .links import index_targets, references
from .lists import LISTS, DataLists
from .merges import describe_merges, merges
from .owners import describe_owner, describe_volatile, engine_owners, table_owners
from .registry import APPLICATIONS, lookup
from .schema import WIRE_NAMES, Schema, render_html
from .wire import Leaf, leaves


def arguments(argv):
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    schema = sub.add_parser(
        "schema", help="look up a name, name#tag or unambiguous type ID"
    )
    schema.add_argument("name")
    schema.add_argument(
        "--app", choices=APPLICATIONS, help="disambiguate a numeric type ID"
    )
    schema.add_argument("--json", action="store_true")
    search = sub.add_parser("search", help="find messages, fields and enum symbols")
    search.add_argument("term")
    raw = sub.add_parser("decode", help="decode one hexadecimal message or tile cell")
    raw.add_argument("layout", help="message name, IWA type ID or tile-cell")
    raw.add_argument("hex", help="hexadecimal bytes, optionally separated by spaces")
    raw.add_argument("--app", choices=APPLICATIONS, help="resolve a numeric type ID")
    raw.add_argument("--json", action="store_true", help="one JSON object per line")
    html = sub.add_parser("html", help="write the standalone searchable HTML reference")
    html.add_argument("output", type=Path)
    html.add_argument(
        "--examples",
        action="store_true",
        help="include field locations and wire examples from test-data/iwork",
    )
    inventory = sub.add_parser(
        "inventory", help="count fields and locate undeclared data"
    )
    inventory.add_argument("sources", type=Path, nargs="+")
    inventory.add_argument(
        "--app", choices=APPLICATIONS, help="registry for detached components"
    )
    inventory.add_argument(
        "--fields", action="store_true", help="include each recognized field"
    )
    inventory.add_argument(
        "--observations",
        action="store_true",
        help="show per-app presence, empty values and enum counts for each field",
    )
    inventory.add_argument(
        "--json", action="store_true", help="one JSON object per line"
    )
    inventory.add_argument(
        "--check",
        action="store_true",
        help="fail for wire mismatches, bad UTF-8 or missing required fields",
    )
    owners = sub.add_parser(
        "owners", help="map table UUIDs to calculation dependencies"
    )
    owners.add_argument("source", type=Path)
    selection = owners.add_mutually_exclusive_group()
    selection.add_argument("--model", type=int, help="table model object ID")
    selection.add_argument(
        "--engine", action="store_true", help="list the entire calculation owner map"
    )
    owners.add_argument(
        "--volatile",
        action="store_true",
        help="include volatile coordinate sets by owner",
    )
    owners.add_argument("--json", action="store_true", help="one JSON object per line")
    edges = sub.add_parser(
        "dependencies", help="compare inline and tiled cell and range precedents"
    )
    edges.add_argument("source", type=Path)
    edges.add_argument("--owner", type=int, help="internal host owner number")
    edges.add_argument("--host", help="calculation coordinate in A1 notation")
    edges.add_argument("--json", action="store_true", help="one JSON object per line")
    merged = sub.add_parser(
        "merges", help="compare merge formulas with the calculation engine"
    )
    merged.add_argument("source", type=Path)
    merged.add_argument("--model", type=int, help="table model object ID")
    merged.add_argument(
        "--check", action="store_true", help="fail if stored copies disagree"
    )
    merged.add_argument("--json", action="store_true", help="one JSON object per line")
    headers = sub.add_parser(
        "headers", help="resolve table header names to cell addresses"
    )
    headers.add_argument("source", type=Path)
    headers.add_argument(
        "--find", help="case-insensitive substring of a header fragment"
    )
    headers.add_argument("--json", action="store_true", help="one JSON object per line")
    fonts = sub.add_parser(
        "chart-fonts", help="trace chart labels to paragraph styles and point sizes"
    )
    fonts.add_argument("source", type=Path)
    fonts.add_argument("--chart", type=int, help="chart drawable object ID")
    fonts.add_argument("--json", action="store_true", help="one JSON object per line")
    grid = sub.add_parser(
        "cells", help="show packed table records and their optional slots"
    )
    grid.add_argument("source", type=Path)
    grid.add_argument("--tile", type=int, help="tile object ID")
    grid.add_argument("--model", type=int, help="table model object ID")
    grid.add_argument("--cell", help="table-relative A1 coordinate")
    grid.add_argument(
        "--both", action="store_true", help="also show inactive compatibility data"
    )
    grid.add_argument(
        "--resolve",
        action="store_true",
        help="resolve list keys and show saved formula errors and warnings",
    )
    grid.add_argument("--json", action="store_true", help="one JSON object per line")
    for command, help_text in (
        ("list", "list the objects in a package or IWA stream"),
        ("links", "trace object and data references in the decoded payloads"),
        ("inspect", "decode each field in the selected messages"),
        ("diff", "compare the fields of matching objects in two saves"),
    ):
        tool = sub.add_parser(command, help=help_text)
        tool.add_argument("source", type=Path)
        if command == "diff":
            tool.add_argument("after", type=Path)
        tool.add_argument(
            "--app", choices=APPLICATIONS, help="registry for a detached component"
        )
        tool.add_argument("--type", help="numeric message type or qualified name")
        tool.add_argument("--object", type=int, help="archive object ID")
        tool.add_argument(
            "--json", action="store_true", help="one JSON object per line"
        )
        if command == "links":
            tool.add_argument("--target", type=int, help="incoming links to this ID")
            tool.add_argument(
                "--kind", choices=("object", "data"), help="target namespace"
            )
        if command in ("inspect", "diff"):
            tool.add_argument(
                "--header",
                action="store_true",
                help="inspect ArchiveInfo in place of the message payload",
            )
        if command != "list":
            tool.add_argument(
                "--find", help="case-insensitive substring of a field path"
            )
            tool.add_argument(
                "--depth",
                type=int,
                default=16,
                metavar="0..32",
                choices=range(33),
                help="maximum nested message depth",
            )
    return parser.parse_args(argv)


def describe(schema, args):
    key, mark, tag = args.name.partition("#")
    name = schema.resolve(key, args.app)
    entry = schema.describe(name)
    if mark:
        if not tag.isdecimal() or entry["kind"] != "message":
            raise ValueError(f"expected a message and a field number in {args.name!r}")
        entry["fields"] = [v for v in entry["fields"] if v["number"] == int(tag)]
        if not entry["fields"]:
            raise ValueError(f"no field {tag} in {name}")
    if args.json:
        print(json.dumps(entry, ensure_ascii=False, indent=2))
        return
    print(f"{entry['kind']} {name}  {entry['source']}")
    if entry["kind"] == "enum":
        for number, symbol in entry["values"]:
            print(f"  {number:>5}  {symbol}")
        return
    for registry in entry["registries"]:
        print(f"  IWA type {registry['id']} in {', '.join(registry['apps'])}")
    for low, high in entry["extensions"]:
        print(f"  Extension range {low}..{high}")
    for item in entry["fields"]:
        suffix = [f"wire {item['wire']} ({WIRE_NAMES[item['wire']]})"]
        suffix.append(f"key {item['key_hex']}")
        if "alternate_key_hex" in item:
            other = "unpacked" if item["packed"] else "packed"
            suffix.append(f"{other} key {item['alternate_key_hex']}")
        if item["packed"]:
            suffix.append(f"packed elements use wire {item['element_wire']}")
        if item["default"] is not None:
            suffix.append(f"default {item['default']!r}")
        if item["extension"]:
            suffix.append(f"extension {item['extension']}")
        if item["deprecated"]:
            suffix.append("deprecated")
        declaration = f"{item['label']} {item['type']} {item['name']}"
        print(f"  {item['number']:>5}  {declaration}  {', '.join(suffix)}")
        if item["meaning"]:
            print(f"         {item['basis']} · {item['meaning']}")
        for address in item.get("related", ()):
            if f"`{address}`" not in item["meaning"]:
                print(f"         Related {address}")


def load_records(path: Path, args):
    records = list(read(path))
    detected = application(records)
    if args.app and detected and args.app != detected:
        raise ValueError(f"{path.name} has a {detected} document root")
    app = args.app or detected
    return app, records


def choose(path: Path, args):
    app, records = load_records(path, args)
    counts = Counter()
    selected = {}
    headers = set()
    for r in records:
        if args.object is not None and args.object != r.identifier:
            continue
        name = lookup(r.schema_type, app)
        if args.type and args.type not in (str(r.type_id), name):
            continue
        if getattr(args, "header", False):
            header = r.member, r.header_offset
            if header in headers:
                continue
            headers.add(header)
        key = (r.identifier, r.type_id)
        selected[(*key, counts[key])] = (r, name)
        counts[key] += 1
    return app, selected, records


def emit(args, info: dict, text: str):
    if args.json:
        print(json.dumps(info, ensure_ascii=False))
    else:
        print(text)


def identity(key, record: Record, name: str | None) -> tuple[dict, str]:
    identifier, type_id, index = key
    meta = {
        "member": record.member,
        "object": identifier,
        "type": type_id,
        "name": name,
        "occurrence": index,
        "message_index": record.index,
    }
    label = f"{identifier}/{type_id}[{index}]"
    if record.base_type is not None:
        meta["base_type"] = record.base_type
        label += f" (diff of {record.base_type})"
    return meta, label


def body(record, name, header):
    if header:
        return "TSP.ArchiveInfo", record.header, record.header_offset
    return name, record.payload, record.offset


def matches(args, path):
    return not args.find or args.find.casefold() in path.casefold()


def links(schema, args, selected, targets):
    for key, (record, name) in selected.items():
        meta, label = identity(key, record, name)
        for link in references(schema, record, name, targets, args.depth):
            if args.kind and link["kind"] != args.kind:
                continue
            if args.target is not None and link["target"] != args.target:
                continue
            if not matches(args, link["path"]):
                continue
            target = link["status"]
            if target == "found":
                if link["kind"] == "object":
                    description = link["target_name"] or link.get("role", "?")
                    target = (
                        f"{link['target_type']} {description} {link['target_member']!r}"
                    )
                else:
                    target = (
                        repr(link["filename"])
                        if link["filename"]
                        else "no local filename"
                    )
                    if link["materialized_length"] is not None:
                        target += f" ({link['materialized_length']} bytes)"
                    if link["document_resource_locator"]:
                        target += f" locator {link['document_resource_locator']!r}"
                    if (
                        link["preferred_filename"]
                        and link["preferred_filename"] != link["filename"]
                    ):
                        target += f" preferred {link['preferred_filename']!r}"
            suffix = "" if link["declared"] else " (absent from header list)"
            emit(
                args,
                {**meta, **link},
                f"{label} @{link['offset']} {link['path']} → "
                f"{link['kind']} {link['target']} {target}{suffix}",
            )


def display_leaf(args, leaf, meta, prefix=""):
    span = f"@{leaf.offset}+{leaf.size}"
    emit(
        args,
        {**meta, **asdict(leaf)},
        f"{prefix}{span} w{leaf.wire} {leaf.path} = {leaf.value}",
    )


def inspect(schema, args, selected):
    for key, (record, name) in selected.items():
        meta, label = identity(key, record, name)
        if args.command == "list":
            span = f"@{record.offset}+{len(record.payload)}"
            emit(
                args,
                dict(**meta, offset=record.offset, size=len(record.payload)),
                f"{label} {name or '?'} {record.member!r} {span}",
            )
            continue
        for leaf in leaves(schema, *body(record, name, args.header), args.depth):
            if matches(args, leaf.path):
                display_leaf(args, leaf, meta, f"{label} {record.member!r} ")


def changes(schema, a, b, depth):
    """Compare encoded leaves, then account for changes to the surrounding message."""

    def flatten(parts):
        name, payload, offset = parts
        result = {}
        for item in leaves(schema, name, payload, offset, depth):
            pos = item.offset - offset
            result[item.path] = (item, payload[pos : pos + item.size])
        return result

    before, after = flatten(a), flatten(b)
    changed = False
    for path in sorted(before.keys() | after.keys()):
        x, raw_x = before.get(path, (None, None))
        y, raw_y = after.get(path, (None, None))
        if raw_x != raw_y:
            changed = True
            yield path, x, y
    if not changed and a[1] != b[1]:

        def marker(parts):
            _, data, start = parts
            return Leaf(
                "encoding", start, len(data), -1, hashlib.sha256(data).hexdigest()
            )

        yield "encoding", marker(a), marker(b)


def compare(schema, args, before, after):
    missing = (None, None)
    for key in dict.fromkeys([*before, *after]):
        x, left = before.get(key, missing)
        y, right = after.get(key, missing)
        meta, label = identity(key, y or x, right or left)
        if not x or not y:
            action = "added" if y else "removed"
            emit(
                args,
                {**meta, "change": action},
                f"{label} {right or left or '?'} {action}",
            )
            continue
        a, b = body(x, left, args.header), body(y, right, args.header)
        if a[1] == b[1]:
            continue
        for path, u, v in changes(schema, a, b, args.depth):
            if matches(args, path):
                delta = {
                    "before": asdict(u) if u else None,
                    "after": asdict(v) if v else None,
                }
                old, new = (u.value if u else "∅"), (v.value if v else "∅")
                suffix = " (encoding changed)" if old == new else ""
                emit(
                    args,
                    {**meta, **delta, "path": path},
                    f"{label} {path}  {old} → {new}{suffix}",
                )


def menu_summary(menu):
    if menu["status"] != "found":
        return menu["status"]
    items = []
    for item in menu["items"]:
        if item["kind"] == 1:
            items.append("nil")
        elif "text" in item:
            text = json.dumps(item["text"], ensure_ascii=False)
            items.append(text + ("…" if item.get("truncated") else ""))
        else:
            items.append(f"type {item['kind']}")
    if menu.get("truncated"):
        items.append("…")
    return f"menu {menu['target']} [" + ", ".join(items) + "]"


def slot_summary(slot):
    label = f"{slot['name']}@+{slot['offset']}={slot['value']}"
    if "format_role" in slot:
        label += f" [{slot['format_role']}]"
    if "resolution" not in slot:
        return label
    result = slot["resolution"]
    if result["status"] != "found":
        return f"{label} ({result['status']})"
    if "text" in result:
        value = json.dumps(result["text"], ensure_ascii=False)
    elif "target" in result:
        value = f"object {result['target']} {result['target_name'] or result['target_type']}"
    else:
        value = ", ".join(
            f"{field['path'].split('.')[-1]}={field['value']}"
            for field in result["fields"]
        )
        if "interaction" in result:
            value = result["interaction"] + ", " + value
        if "menu" in result:
            value += ", " + menu_summary(result["menu"])
    suffix = "…" if result.get("truncated") else ""
    return f"{label} (list {result['list']} → {value}{suffix})"


def cell_summary(row):
    keys = ("kind", "flags", "explicit", "unknown_flags", "opaque", "tail")
    details = " ".join(f"{key}={row[key]}" for key in keys if key in row)
    slots = " ".join(slot_summary(slot) for slot in row.get("slots", []))
    return f"v{row['version']} {details} {slots}".rstrip()


def decode(args, catalog):
    data = bytes.fromhex(args.hex)
    if args.layout == "tile-cell":
        row = unpack_cell(data)
        emit(args, row, cell_summary(row))
        return
    schema = Schema.load(catalog)
    name = schema.resolve(args.layout, args.app)
    if name not in schema.messages:
        raise ValueError(f"expected a message, {name} is an enum")
    for leaf in leaves(schema, name, data, 0):
        display_leaf(args, leaf, {"name": name})


def grid(args, catalog):
    records = list(read(args.source))
    owners = tile_map(records)
    lists = DataLists(records, Schema.load(catalog)) if args.resolve else None
    diagnostics = (
        table_diagnostics(lists.objects, application(records)) if lists else {}
    )
    found = False
    for record in records:
        if (
            record.type_id != 6002
            or args.tile is not None
            and args.tile != record.identifier
        ):
            continue
        for row in cells(record, owners, "both" if args.both else "active"):
            if args.cell and args.cell.upper() != row["cell"]:
                continue
            if args.model is not None and args.model != row["model"]:
                continue
            found = True
            address = row["cell"] or f"row={row['row']},col={row['column']}"
            if row["model_type"] == 6316:
                address = "summary:" + address
            label = (
                f"{row['model']}/{row['tile']} {address} #{row['buffer']} "
                f"@{row['offset']}+{row['size']}"
            )
            if lists:
                for slot in row.get("slots", []):
                    if slot["name"] in LISTS:
                        slot["resolution"] = lists.resolve(row["model"], slot)
            entries = diagnostics.get((row["model"], row["cell"]), ())
            if entries:
                row["diagnostics"] = entries
            notes = " ".join(describe_diagnostic(item) for item in entries)
            emit(args, row, f"{label} {cell_summary(row)} {notes}".rstrip())
    if not found:
        raise ValueError("no stored cells match the selection")


def show_owners(args):
    records = list(read(args.source))
    if args.engine:
        for item in engine_owners(
            records, application(records), volatile=args.volatile
        ):
            emit(args, item, describe_owner(item))
        return
    found = False
    for item in table_owners(
        records, application(records), args.model, volatile=args.volatile
    ):
        found = True
        path = ".".join(map(str, item["path"]))
        label = f"{item['model']} #{path} {item['role']} {item['uuid'] or '?'}"
        if "owner" in item:
            label += f" → owner {item['owner']}"
        if "object" in item:
            label += f" → {item['object']}/4008 {item['member']!r} @{item['offset']}"
        if item["status"] != "found":
            label += " (" + item["status"] + ")"
        if "volatile" in item:
            label += "  " + describe_volatile(item["volatile"])
        emit(args, item, label)
    if not found:
        raise ValueError("no table models match the selection")


def show_dependencies(args):
    records = list(read(args.source))
    found = False
    for item in dependencies(records, application(records), args.owner, args.host):
        found = True
        emit(args, item, describe_dependency(item))
    if not found and (args.host is not None or args.owner is not None):
        raise ValueError("no saved dependencies match the selection")


def show_merges(args):
    records = list(read(args.source))
    found = False
    failures = 0
    for item in merges(records, application(records), args.model):
        found = True
        failures += bool(item["issues"])
        emit(args, item, describe_merges(item))
    if not found:
        raise ValueError("no modern merge owners match the selection")
    if args.check and failures:
        raise ValueError(f"tables with inconsistent merge records: {failures}")


def show_headers(args):
    records = list(read(args.source))
    for item in header_names(records, application(records)):
        if args.find and args.find.casefold() not in item["fragment"].casefold():
            continue
        if item["uses"] is None:
            label = "uses absent"
        else:
            uses = [
                f"{row['model']}!{row['cell']}"
                if "cell" in row
                else f"{row.get('model', row['table_uuid'])}!? ({row['status']})"
                for row in item["uses"]
            ]
            label = ", ".join(uses) if uses else "no uses"
        emit(
            args,
            item,
            f"{item['tile']}/6365 @{item['offset']} {item['fragment']!r} {item['precedent']} → {label}",
        )


def show_chart_fonts(args):
    found = False
    for item in chart_fonts(list(read(args.source)), args.chart):
        found = True
        emit(args, item, describe_font(item))
    if not found:
        raise ValueError("no chart paragraph slots match the selection")


def export_html(args, catalog):
    if catalog is None:
        schema = Schema.load()
        page = schema.html(native_examples(schema) if args.examples else None)
    else:
        if args.examples and not catalog["examples"]:
            raise ValueError("rebuild the portable inspector with --examples")
        page = render_html(catalog if args.examples else {**catalog, "examples": {}})
    # Refuse to overwrite a source document or previous reference.
    with args.output.open("x", encoding="utf-8") as output:
        output.write(page)


def run(args, catalog=None):
    if args.command == "html":
        return export_html(args, catalog)
    if args.command == "decode":
        return decode(args, catalog)
    if args.command == "cells":
        return grid(args, catalog)
    if args.command == "owners":
        return show_owners(args)
    if args.command == "dependencies":
        return show_dependencies(args)
    if args.command == "merges":
        return show_merges(args)
    if args.command == "headers":
        return show_headers(args)
    if args.command == "chart-fonts":
        return show_chart_fonts(args)
    if args.command == "list":
        schema = None
    else:
        schema = Schema.load(catalog)
    if args.command == "schema":
        describe(schema, args)
    elif args.command == "search":
        for match in schema.search(args.term):
            print(match)
    elif args.command == "inventory":
        inventory = Inventory(schema, observations=args.observations)
        for path in args.sources:
            app, records = load_records(path, args)
            inventory.add(records, app)
            del records
        for row in inventory.rows(args.fields or args.observations):
            emit(args, row, describe_row(row))
        if args.check and any(key[0] in MALFORMED for key in inventory.issues):
            raise ValueError("inventory found incompatible fields")
    else:
        app, selected, records = choose(args.source, args)
        if args.command == "diff":
            other, second, _ = choose(args.after, args)
            if app != other:
                raise ValueError(
                    "different registries, specify --app for an isolated stream"
                )
            if not selected and not second:
                raise ValueError("no messages match the selection")
            compare(schema, args, selected, second)
        else:
            if not selected:
                raise ValueError("no messages match the selection")
            if args.command == "links":
                links(schema, args, selected, index_targets(records, app))
            else:
                inspect(schema, args, selected)


def main(argv=None, *, catalog=None):
    args = arguments(argv)
    try:
        run(args, catalog)
    except BrokenPipeError:
        return 0
    except (
        ImportError,
        OSError,
        RuntimeError,
        ValueError,
        zipfile.BadZipFile,
        zlib.error,
    ) as exc:
        print(f"iwork: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
