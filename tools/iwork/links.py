"""Follow typed payload references and compare them with MessageInfo summaries."""

from __future__ import annotations

from .registry import lookup
from .wire import MAX_FIELDS, blob, fields, tokens, varint

REFERENCES = {"TSP.Reference": "object", "TSP.DataReference": "data"}
ASSET_NAMES = {3: "preferred_filename", 4: "filename", 5: "document_resource_locator"}


def header_links(data):
    """An ID list may mix several packed chunks and ordinary occurrences."""
    declared = {"object": set(), "data": set()}
    budget = MAX_FIELDS
    for item in tokens(data):
        if item.tag not in (5, 6):
            continue
        ids = declared["object" if item.tag == 5 else "data"]
        if item.wire == 0:
            ids.add(item.value)
        elif item.wire == 2:
            pos = 0
            while pos < len(item.value):
                budget -= 1
                if budget < 0:
                    raise ValueError("too many packed references")
                value, pos = varint(item.value, pos)
                ids.add(value)
        else:
            raise ValueError("invalid MessageInfo reference list")
    return declared


def asset_entries(record):
    """Read the data inventory without opening assets or following locators."""
    for tag in tokens(record.payload):
        if tag.tag != 4:
            continue
        if tag.wire != 2:
            raise ValueError("invalid data inventory entry")
        number = length = None
        names = dict.fromkeys(ASSET_NAMES.values())
        for field in tokens(tag.value):
            if field.tag == 1:
                if field.wire or number is not None:
                    raise ValueError("invalid or duplicate data ID")
                number = field.value
            elif field.tag in ASSET_NAMES:
                key = ASSET_NAMES[field.tag]
                if field.wire != 2 or names[key] is not None:
                    raise ValueError(f"invalid or duplicate asset {key}")
                names[key] = (
                    field.value.decode("utf-8")
                    if len(field.value) <= 512
                    else blob(field.value)
                )
            elif field.tag == 18:
                if field.wire or length is not None:
                    raise ValueError("invalid or duplicate materialized length")
                length = field.value
        if number is None:
            raise ValueError("missing data ID")
        yield number, {**names, "materialized_length": length}


def index_targets(records, app):
    """An ambiguous ID must not silently pick the last matching archive."""
    targets = {"object": {}, "data": {}}

    def add(kind, number, target):
        index = targets[kind]
        if number in index:
            index[number] = {"status": "ambiguous"}
        else:
            if len(index) >= MAX_FIELDS:
                raise ValueError("too many reference targets")
            index[number] = {"status": "found", **target}

    for r in records:
        if r.index == 0 and r.identifier is not None:
            add(
                "object",
                r.identifier,
                {
                    "target_type": r.type_id,
                    "target_name": lookup(r.schema_type, app),
                    "target_size": len(r.payload),
                    "target_member": r.member,
                },
            )
        if r.type_id == 11006:
            for number, target in asset_entries(r):
                add("data", number, target)
    return targets


def references(schema, record, name, targets, depth):
    if not name:
        return
    declared = header_links(record.message_info)
    previous = None
    for scope, path, _, field, base in fields(
        schema, name, record.payload, record.offset, depth
    ):
        if scope not in REFERENCES or field.tag != 1 or field.wire != 0:
            continue
        kind = REFERENCES[scope]
        number = field.value
        link = {
            "path": path,
            "offset": base + field.start,
            "size": field.end - field.start,
            "kind": kind,
            "target": number,
            "declared": number in declared[kind],
            **targets[kind].get(number, {"status": "unresolved"}),
        }
        # Zero bytes cannot identify a protobuf declaration. Describe only
        # the observed position in an ordered path, leaving the type opaque.
        if link.get("target_size") == 0:
            if link["target_type"] == 219 and path.endswith(
                ".ordered_selections#1[0].identifier#1[0]"
            ):
                link["role"] = "document selection marker"
            if (
                link["target_type"] == 6283
                and name == "TN.UIStateArchive"
                and path.endswith(".ordered_selections#1[5].identifier#1[0]")
                and previous
                == (
                    path.replace(
                        ".ordered_selections#1[5]", ".ordered_selections#1[4]"
                    ),
                    6030,
                )
            ):
                link["role"] = "control selection marker"
        previous = path, link.get("target_type")
        yield link
