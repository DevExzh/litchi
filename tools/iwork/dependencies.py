"""Trace cell and rectangle precedents in modern iWork calculation archives."""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass

from .archive import object_index
from .cells import address, required, singular
from .lists import reference
from .owners import owner_directory, uuid_from_words
from .wire import MAX_FIELDS, repeated_messages, repeated_uint32


@dataclass(frozen=True)
class _Entry:
    host: str
    inputs: tuple[tuple[int, str], ...]
    dirty: int = 0
    cycle: bool = False
    calculated: bool = False

    def signature(self):
        # Both copies must retain the same multiplicities and host state.
        return tuple(sorted(self.inputs)), self.dirty, self.cycle, self.calculated


def _address(column, row):
    if not (0 <= column <= 0xFFFFFFFF and 0 <= row <= 0xFFFFFFFF):
        raise ValueError("invalid dependency coordinate")
    return address(row, column)


def _coordinate(data):
    fields = singular(data, {1: 5, 2: 0, 3: 0})
    if 1 in fields:
        raise ValueError("unsupported packed calculation coordinate")
    return required(fields, 2), required(fields, 3)


def _cell(data, owner):
    fields = singular(data, {1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 2})
    host = _address(required(fields, 1), required(fields, 2))
    if any(fields[tag].value > 1 for tag in (4, 5) if tag in fields):
        raise ValueError("invalid dependency flag")
    data = fields[6].value if 6 in fields else b""
    rows, columns, ext_rows, ext_columns, owners = (
        repeated_uint32(data, tag) for tag in range(1, 6)
    )
    if len(rows) != len(columns) or not len(ext_rows) == len(ext_columns) == len(
        owners
    ):
        raise ValueError("partial cell dependency tuple")
    local = tuple((owner, _address(c, r)) for r, c in zip(rows, columns))
    explicit = tuple(
        (key, _address(c, r)) for r, c, key in zip(ext_rows, ext_columns, owners)
    )
    return _Entry(
        host,
        local + explicit,
        fields[3].value if 3 in fields else 0,
        4 in fields and bool(fields[4].value),
        5 in fields and bool(fields[5].value),
    )


def _rectangle(host, target, left, top, right, bottom):
    if left > right or top > bottom:
        raise ValueError("invalid dependency rectangle")
    span = f"{_address(left, top)}:{_address(right, bottom)}"
    return _Entry(host, ((target, span),))


def _inline_range(data, identities):
    fields = singular(data, {1: 0, 2: 0, 3: 2, 4: 2})
    host = _address(required(fields, 2), required(fields, 1))
    if (3 in fields) == (4 in fields):
        raise ValueError("expected exactly one range reference")
    if 4 in fields:
        ref = singular(fields[4].value, {1: 0, 2: 2})
        target = required(ref, 1)
        bounds = singular(required(ref, 2), {1: 0, 2: 0, 3: 0, 4: 0})
        first = 1
    else:
        bounds = singular(fields[3].value, {1: 2, 2: 0, 3: 0, 4: 0, 5: 0})
        target = identities.get(uuid_from_words(required(bounds, 1)))
        first = 2
    return _rectangle(
        host, target, *(required(bounds, k) for k in range(first, first + 4))
    )


def _tile_range(data, target):
    pair = singular(data, {1: 2, 2: 2})
    host = _address(*_coordinate(required(pair, 1)))
    rect = singular(required(pair, 2), {1: 2, 2: 2})
    left, top = _coordinate(required(rect, 1))
    size = singular(required(rect, 2), {1: 0, 2: 0})
    width = size[1].value if 1 in size else 1
    height = size[2].value if 2 in size else 1
    if max(width, height) > 0xFFFFFFFF:
        raise ValueError("invalid dependency rectangle size")
    return _rectangle(host, target, left, top, left + width - 1, top + height - 1)


def _entries(objects, record, fields, owner, identities, seen, ranges):
    inline, tiled, tile_type = (5, 15, 4010) if ranges else (4, 13, 4009)
    if inline in fields:
        block = fields[inline]
        base = record.offset + block.end - len(block.value)
        for token in repeated_messages(block.value, 2 if ranges else 1):
            entry = (
                _inline_range(token.value, identities)
                if ranges
                else _cell(token.value, owner)
            )
            yield "inline", entry, record, base + token.start, token.end - token.start
    if tiled not in fields:
        return
    for link in repeated_messages(fields[tiled].value, 1):
        number = reference(link.value)
        tile = objects.get(number)
        if not tile or tile.type_id != tile_type or number in seen:
            raise ValueError(f"missing, mistyped or repeated dependency tile {number}")
        seen.add(number)
        target = required(singular(tile.payload, {1: 0}), 1)
        if not ranges and target != owner:
            raise ValueError(f"cell tile {number} belongs to a different owner")
        for token in repeated_messages(tile.payload, 2 if ranges else 4):
            entry = (
                _tile_range(token.value, target)
                if ranges
                else _cell(token.value, owner)
            )
            yield (
                "tile",
                entry,
                tile,
                tile.offset + token.start,
                token.end - token.start,
            )


def _copies(items):
    keys = {storage: Counter() for storage in ("inline", "tile")}
    for storage, entry, *_ in items:
        keys[storage][entry.signature()] += 1
    if not keys["inline"]:
        return "tile only"
    if not keys["tile"]:
        return "inline only"
    return "match" if keys["inline"] == keys["tile"] else "conflict"


def dependencies(records, app, owner=None, host=None, *, selected_owners=None):
    """Compare each host's saved inputs without expanding any rectangles."""
    objects = object_index(records)
    ids, identities, retired, deps, reverse = owner_directory(
        objects, app, require_targets=True
    )
    active = {
        key
        for key, uid in ids.items()
        if uid is not None
        and identities.get(uid) == key
        and key not in retired
        and key <= 0xFFFFFFFF
    }
    seen = set()
    remaining = MAX_FIELDS
    if host is not None:
        host = host.upper()
    for key, item in deps.items():
        if owner is not None and key != owner:
            continue
        if selected_owners is not None and key not in selected_owners:
            continue
        if item is None:
            raise ValueError(f"duplicate dependency owner {key}")
        uid, info = item
        record = objects[info["object"]]
        fields = singular(record.payload, {3: 0, 4: 2, 5: 2, 13: 2, 15: 2})
        if not any(tag in fields and fields[tag].value for tag in (4, 5, 13, 15)):
            continue
        if key not in active or ids[key] != uid or reverse.get(uid) != key:
            raise ValueError(f"unresolved dependency owner {key}")
        source = {
            "owner": key,
            "owner_uuid": str(uid),
            "owner_object": record.identifier,
            "owner_kind": fields[3].value if 3 in fields else 0,
        }
        if "drawable" in info:
            obj = objects.get(info["drawable"])
            if not obj:
                raise ValueError(f"unresolved drawable for owner {key}")
            source.update(drawable=obj.identifier, drawable_type=obj.type_id)
        for ranges in (False, True):
            groups = defaultdict(list)
            for row in _entries(objects, record, fields, key, identities, seen, ranges):
                entry = row[1]
                remaining -= 1 + len(entry.inputs)
                if remaining < 0:
                    raise ValueError("too many dependency records or inputs")
                if any(number not in active for number, _ in entry.inputs):
                    raise ValueError(
                        f"unresolved input for owner {key} at {entry.host}"
                    )
                if host is None or entry.host == host:
                    groups[entry.host].append(row)
            for cells in groups.values():
                status = _copies(cells)
                for storage, entry, obj, offset, length in cells:
                    result = {
                        **source,
                        "host": entry.host,
                        "kind": "range" if ranges else "cell",
                        "inputs": [
                            {"owner": number, "range" if ranges else "cell": span}
                            for number, span in entry.inputs
                        ],
                        "storage": storage,
                        "copies": status,
                        "object": obj.identifier,
                        "type": obj.type_id,
                        "member": obj.member,
                        "offset": offset,
                        "length": length,
                    }
                    if not ranges:
                        result.update(
                            dirty=entry.dirty,
                            cycle=entry.cycle,
                            calculated=entry.calculated,
                        )
                    yield result


def describe_dependency(row):
    label = f"owner {row['owner']} (kind {row['owner_kind']}"
    if "drawable" in row:
        label += f", drawable {row['drawable']}/{row['drawable_type']}"
    inputs = [f"{item['owner']}!{item[row['kind']]}" for item in row["inputs"][:32]]
    if len(row["inputs"]) > len(inputs):
        inputs.append(f"+{len(row['inputs']) - len(inputs)} more")
    flags = "".join(
        f" {flag}={row[flag]}"
        for flag in ("dirty", "cycle", "calculated")
        if row.get(flag)
    )
    return (
        f"{label}) {row['host']} {row['kind']} ← {', '.join(inputs) or '∅'}{flags}  "
        f"{row['storage']} ({row['copies']}) {row['object']}/{row['type']} "
        f"{row['member']!r} @{row['offset']}+{row['length']}"
    )
