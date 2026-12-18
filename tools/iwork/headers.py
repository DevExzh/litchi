"""Resolve saved table header fragments through their stable axis identities."""

from __future__ import annotations

from dataclasses import dataclass
from uuid import UUID

from .archive import object_index
from .cells import address, required, singular
from .diagnostics import calculation_engine, uuid_from_pair
from .lists import reference
from .owners import table_uuid
from .wire import MAX_FIELDS, tokens, varint


def _messages(data, tag):
    for token in tokens(data):
        if token.tag == tag:
            if token.wire != 2:
                raise ValueError(f"expected a header message at tag {tag}")
            yield token


def _indices(data, tag):
    """Bound the expanded count for both encodings of repeated uint32."""
    result = []
    for token in tokens(data):
        if token.tag != tag:
            continue
        if token.wire == 0:
            result.append(token.value)
        elif token.wire == 2:
            pos = 0
            while pos < len(token.value):
                if len(result) >= MAX_FIELDS:
                    raise ValueError("too many axis indices")
                value, pos = varint(token.value, pos)
                result.append(value)
        else:
            raise ValueError("mistyped axis index")
        if len(result) > MAX_FIELDS:
            raise ValueError("too many axis indices")
    return result


def _axis(data, first, length):
    ids = [uuid_from_pair(t.value) for t in _messages(data, first)]
    index_for_uid = _indices(data, first + 1)
    uid_for_index = _indices(data, first + 2)
    if not len(ids) == len(index_for_uid) == len(uid_for_index) == length:
        raise ValueError("axis map length does not match table dimensions")
    out = {}
    for slot, (uid, index) in enumerate(zip(ids, index_for_uid)):
        if uid in out or index >= length or uid_for_index[index] != slot:
            raise ValueError("ambiguous or inconsistent axis map")
        out[uid] = index
    return out


def _models(objects):
    result = {}
    for record in objects.values():
        if record and record.type_id == 6001:
            raw = singular(record.payload, {1: 2})
            if 1 in raw:
                uid = table_uuid(raw[1].value)
                if uid is not None:
                    result[uid] = None if uid in result else record
    return result


@dataclass
class _Axis:
    positions: dict[UUID, int]
    headers: set[UUID]


@dataclass
class _Table:
    model: int
    columns: _Axis
    rows: _Axis


def _table(record, entry, objects, maps):
    fields = singular(record.payload, {6: 0, 7: 0, 9: 0, 10: 0, 46: 2})
    if 46 not in fields:
        return None
    axes = objects.get(reference(fields[46].value))
    if not axes or axes.type_id != 6267:
        return None
    width, height = required(fields, 7), required(fields, 6)
    if axes.identifier not in maps:
        maps[axes.identifier] = (
            _axis(axes.payload, 1, width),
            _axis(axes.payload, 4, height),
        )
    columns, rows = maps[axes.identifier]
    if len(columns) != width or len(rows) != height:
        raise ValueError("shared axis map has conflicting dimensions")

    # Pivot headers can have synthetic IDs. Only join a listed header to
    # an actual position inside the corresponding leading band.
    def axis(tag, size_tag, positions):
        size = fields[size_tag].value if size_tag in fields else 0
        if size > len(positions):
            raise ValueError("header count exceeds the axis length")
        headers = set()
        for token in _messages(entry, tag):
            uid = uuid_from_pair(token.value)
            if positions.get(uid, size) < size:
                headers.add(uid)
        return _Axis(positions, headers)

    return _Table(record.identifier, axis(6, 10, columns), axis(5, 9, rows))


def _tables(manager, objects):
    models = _models(objects)
    tables, maps = {}, {}
    for token in _messages(manager.payload, 3):
        fields = singular(token.value, {1: 2, 3: 0})
        uid = uuid_from_pair(required(fields, 1))
        model = models.get(uid)
        if uid in tables or not model or (3 in fields and fields[3].value):
            tables[uid] = None
        else:
            tables[uid] = _table(model, token.value, objects, maps)
    return tables


def _resolve(owner, table, col, row):
    item = {"table_uuid": str(owner), "column_uuid": str(col), "row_uuid": str(row)}
    if table is None:
        item["status"] = "unavailable table or map"
        return item
    item["model"] = table.model
    x = table.columns.positions.get(col)
    y = table.rows.positions.get(row)
    if x is None or y is None:
        item["status"] = "missing axis identity"
    elif col not in table.columns.headers and row not in table.rows.headers:
        item["status"] = "outside current headers"
    else:
        item["status"] = "found"
        item["cell"] = address(y, x)
    return item


def _uses(data, tables):
    result = []
    for group in _messages(data, 1):
        fields = singular(group.value, {1: 2, 2: 2})
        owner = uuid_from_pair(required(fields, 1))
        table = tables.get(owner)
        for column in _messages(required(fields, 2), 1):
            col = uuid_from_pair(required(singular(column.value, {1: 2}), 1))
            for entry in _messages(column.value, 2):
                if len(result) >= MAX_FIELDS:
                    raise ValueError("too many uses of one header name")
                result.append(_resolve(owner, table, col, uuid_from_pair(entry.value)))
    return result


def header_names(records, app):
    """Yield one row per name, including unused fragments and unresolved uses."""
    objects = object_index(records)
    engine = singular(calculation_engine(objects, app), {14: 2})
    if 14 not in engine:
        raise ValueError("no rooted header-name manager")
    manager = objects.get(reference(engine[14].value))
    if not manager or manager.type_id != 6366:
        raise ValueError("missing or ambiguous header-name manager")
    tables = _tables(manager, objects)
    seen = set()
    for link in _messages(manager.payload, 4):
        number = reference(link.value)
        tile = objects.get(number)
        if not tile or tile.type_id != 6365 or number in seen:
            raise ValueError("missing or ambiguous header-name tile")
        seen.add(number)
        for entry in _messages(tile.payload, 3):
            fields = singular(entry.value, {1: 2, 2: 2, 3: 2})
            name = required(fields, 1).decode("utf-8")
            coord = singular(required(fields, 2), {1: 5, 2: 0, 3: 0})
            precedent = {
                key: coord[tag].value
                for tag, key in [(2, "column"), (3, "row")]
                if tag in coord
            }
            if 1 in coord:
                precedent["packed"] = int.from_bytes(coord[1].value, "little")
            yield {
                "manager": manager.identifier,
                "tile": number,
                "member": tile.member,
                "offset": tile.offset + entry.start,
                "fragment": name,
                "precedent": precedent,
                "uses": _uses(fields[3].value, tables) if 3 in fields else None,
            }
