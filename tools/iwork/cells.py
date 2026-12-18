"""The buffers inside TST.TileRowInfo are binary records, not protobufs."""

from __future__ import annotations

import struct
from decimal import Decimal

from .wire import Token, blob, take, tokens

# In version 5 the bit number gives the slot order. Each optional slot is a
# little-endian uint32 except for the three inline scalar representations.
SLOTS = (
    "decimal",
    "double",
    "date_seconds",
    "string_id",
    "rich_text_id",
    "style_id",
    "text_style_id",
    "conditional_style_id",
    "applied_rule",
    "formula_id",
    "control_id",
    "error_id",
    "format_kind",
    "number_format_id",
    "currency_format_id",
    "date_format_id",
    "duration_format_id",
    "text_format_id",
    "boolean_format_id",
    "comment_id",
    "import_warning_word",
)
MODERN = tuple(enumerate(SLOTS))

# The older layout is not in bit order. Keep unknown words visible.
LEGACY = (
    (1, "opaque_1"),
    (7, "opaque_7"),
    (10, "opaque_10"),
    (11, "opaque_11"),
    (2, "opaque_2"),
    (3, "formula_id"),
    (8, "error_id"),
    (9, "rich_text_id"),
    (12, "comment_id"),
    (13, "opaque_13"),
    (4, "string_id"),
    (5, "double"),
    (6, "date_seconds"),
    (16, "opaque_16"),
    (19, "opaque_19"),
    (17, "opaque_17"),
    (18, "opaque_18"),
    (20, "opaque_20"),
    (21, "opaque_21"),
    (22, "opaque_22"),
    (23, "opaque_23"),
)


def decimal_value(raw: bytes) -> str:
    bits = int.from_bytes(raw, "little")
    exponent = (bits >> 113) & 0x3FFF
    coefficient = bits & ((1 << 113) - 1)
    if exponent >= 0x3000 or coefficient >= 10**34:
        return "outside finite layout " + blob(raw)
    # Construct from a tuple so the decimal context cannot round the low digits.
    digits = tuple(map(int, str(coefficient)))
    return str(Decimal((bits >> 127, digits, exponent - 6176)))


def unpack_cell(data: bytes) -> dict:
    if not data:
        raise ValueError("empty cell record")
    version = data[0]
    if version > 5:
        return {"version": version, "opaque": blob(data)}
    header, cursor = take(data, 0, 8 if version <= 1 else 12)
    flags = int.from_bytes(
        header[8:] if version == 5 else header[4:6] if version <= 1 else header[4:8],
        "little",
    )
    result = {
        "version": version,
        "kind": header[1 if version >= 4 else 2],
        "header": header.hex(),
        "flags": f"0x{flags:08x}",
    }
    if version == 5:
        result["explicit"] = f"0x{int.from_bytes(header[6:8], 'little'):04x}"
    unknown = flags
    slots = []
    for bit, name in MODERN if version == 5 else LEGACY:
        if not flags & (1 << bit):
            continue
        unknown &= ~(1 << bit)
        offset = cursor
        if name == "decimal":
            raw, cursor = take(data, cursor, 16)
            value = decimal_value(raw)
        elif name in ("double", "date_seconds"):
            raw, cursor = take(data, cursor, 8)
            value = repr(struct.unpack("<d", raw)[0])
        else:
            raw, cursor = take(data, cursor, 4)
            value = int.from_bytes(raw, "little")
        slots.append(
            {
                "bit": bit,
                "name": name,
                "offset": offset,
                "value": value,
                "raw": raw.hex(),
            }
        )
    result["slots"] = slots
    if version == 5 and flags & (1 << 12):
        identify_format_slots(slots)
    if unknown:
        result["unknown_flags"] = f"0x{unknown:08x}"
    if cursor < len(data):
        result["tail"] = blob(data[cursor:])
    return result


def identify_format_slots(slots: list[dict]) -> None:
    """Label the family selector's primary key independently of list resolution."""
    fields = {slot["bit"]: slot for slot in slots if 12 <= slot["bit"] <= 18}
    family = fields[12]["value"]
    primary = 12 + family
    if family not in range(1, 7) or primary not in fields:
        return
    fields[primary]["format_role"] = "primary"
    # Decimal cells can retain Text. Currency, Duration and Text can
    # each retain a generic Number entry. Leave other pairings unclassified.
    secondary = {1: 17, 2: 13, 4: 13, 5: 13}.get(family)
    if secondary in fields and len(fields) == 3:
        fields[secondary]["format_role"] = "secondary"


def singular(data: bytes, layout: dict[int, int]) -> dict[int, Token]:
    fields = {}
    for token in tokens(data):
        if token.tag in layout:
            if token.wire != layout[token.tag] or token.tag in fields:
                raise ValueError(f"ambiguous or mistyped field {token.tag}")
            fields[token.tag] = token
    return fields


def required(fields, tag):
    if tag not in fields:
        raise ValueError(f"missing field {tag}")
    return fields[tag].value


def stores(records):
    """The summary model uses the same DataStore at a different field number."""
    for record in records:
        tag = {6001: 4, 6316: 2}.get(record.type_id)
        if not tag:
            continue
        model = singular(record.payload, {tag: 2})
        if tag in model:
            yield record, model[tag].value


def row_origins(tree: Token | None):
    origins = {}
    if tree is not None:
        for node in tokens(tree.value):
            if node.tag != 1:
                continue
            if node.wire != 2:
                raise ValueError("invalid row tile tree")
            pair = singular(node.value, {1: 0, 2: 0})
            index = required(pair, 2)
            if index in origins:
                raise ValueError("ambiguous tile origin")
            origins[index] = required(pair, 1)
    return origins


def tile_map(records):
    """Index model-owned tile positions. An isolated tile has no absolute row."""
    owners = {}
    for record, data in stores(records):
        store = singular(data, {3: 2, 9: 2, 10: 2})
        if 3 not in store:
            continue
        origins = row_origins(store.get(9))
        has_column_tree = 10 in store and bool(store[10].value)
        storage = store[3].value
        size = singular(storage, {2: 0}).get(2)
        for entry in tokens(storage):
            if entry.tag != 1:
                continue
            if entry.wire != 2:
                raise ValueError("invalid tile entry")
            item = singular(entry.value, {1: 0, 2: 2})
            index = required(item, 1)
            reference = singular(required(item, 2), {1: 0})
            target = required(reference, 1)
            origin = origins.get(index)
            if not origins:
                origin = (
                    index * size.value
                    if size and size.value
                    else 0
                    if not index
                    else None
                )
            if has_column_tree:
                origin = None
            if target in owners:
                owners[target] = (None, None, None)
            else:
                owners[target] = record.identifier, origin, record.type_id
    return owners


def spans(storage: bytes, offsets: bytes, wide: bool):
    if len(offsets) % 2 or len(offsets) > 2 * 65536:
        raise ValueError("invalid tile offset array length")
    previous = None
    for column, (word,) in enumerate(struct.iter_unpack("<H", offsets)):
        if word == 0xFFFF:
            continue
        start = word * (4 if wide else 1)
        if start >= len(storage) or (previous and start <= previous[1]):
            raise ValueError("tile offset outside row or out of order")
        if previous:
            yield (*previous, start)
        elif start:
            raise ValueError("unclaimed bytes before first cell")
        previous = (column, start)
    if previous:
        yield (*previous, len(storage))
    elif storage:
        raise ValueError("row has data without offsets")


def address(row, column):
    label = ""
    column += 1
    while column:
        column, i = divmod(column - 1, 26)
        label = chr(65 + i) + label
    return f"{label}{row + 1}"


def cells(record, owners, representation="active"):
    model, origin, model_type = owners.get(record.identifier, (None, None, None))
    for token in tokens(record.payload):
        if token.tag != 5:
            continue
        if token.wire != 2:
            raise ValueError("invalid tile row")
        fields = singular(token.value, {1: 0, 2: 0, 3: 2, 4: 2, 6: 2, 7: 2, 8: 0})
        row = required(fields, 1)
        width = fields[8].value if 8 in fields else 0
        if width not in (0, 1):
            raise ValueError("invalid offset width flag")
        for pair in (3, 6):
            if (pair in fields) != (pair + 1 in fields):
                raise ValueError(
                    f"incomplete buffer pair {pair}/{pair + 1} in tile row {row}"
                )
        active = 6 if 6 in fields else 3
        # Wide rows can use identical four-byte markers in both compatibility
        # fields. The marker is neither a cell nor an offset pair.
        placeholder = (
            active == 6
            and width == 1
            and 3 in fields
            and 4 in fields
            and fields[3].value == fields[4].value == b"\xf0\x9f\xa4\xa0"
        )
        tags = [active] if representation == "active" else [3, 6]
        for tag in tags:
            if tag == 3 and placeholder:
                continue
            if tag not in fields and tag + 1 not in fields and representation == "both":
                continue
            storage, offsets = required(fields, tag), required(fields, tag + 1)
            offset = (
                record.offset
                + token.end
                - len(token.value)
                + fields[tag].end
                - len(storage)
            )
            positions = list(spans(storage, offsets, bool(width)))
            if tag == active and len(positions) != required(fields, 2):
                raise ValueError(f"cell_count disagrees with offsets in tile row {row}")
            for column, start, end in positions:
                yield {
                    "model": model,
                    "model_type": model_type,
                    "tile": record.identifier,
                    "row": row,
                    "column": column,
                    "cell": address(origin + row, column)
                    if origin is not None
                    else None,
                    "buffer": tag,
                    "active": tag == active,
                    "member": record.member,
                    "legacy_marker": placeholder,
                    "offset": offset + start,
                    "size": end - start,
                    **unpack_cell(storage[start:end]),
                }
