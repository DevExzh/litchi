"""Join a table's persistent identities to its modern calculation owner records."""

from __future__ import annotations

from uuid import UUID

from .archive import object_index
from .cells import address, required, singular
from .diagnostics import tracker, uuid_from_pair
from .lists import reference
from .wire import MAX_FIELDS, tokens, varint


def uuid_from_words(data):
    """Only the four-word CFUUID encoding has an established byte order here."""
    parts = singular(data, {1: 2, 2: 0, 3: 0, 4: 0, 5: 0})
    if 1 in parts or len(parts) != 4:
        return None
    words = [parts[i].value for i in range(2, 6)]
    if any(x > 0xFFFFFFFF for x in words):
        raise ValueError("invalid 32-bit UUID component")
    return UUID(bytes=b"".join(x.to_bytes(4, "little") for x in words))


def table_uuid(data):
    if len(data) not in (32, 36, 38):
        return None
    try:
        return UUID(data.decode("ascii"))
    except ValueError:
        return None


# TableModelArchive tag path, role and identity encoding. The first path is
# also the base for owners derived from this table.
ROLES = (
    ((1,), "grid", table_uuid),
    ((39,), "conditional styles", uuid_from_words),
    ((47, 1), "merges", uuid_from_words),
    ((70, 1), "hidden states", uuid_from_pair),
    ((82, 1), "pencil annotations", uuid_from_words),
    ((84, 1), "haunted owner", uuid_from_pair),
    ((93, 1), "spill", uuid_from_pair),
)


def _put(index, key, value):
    index[key] = None if key in index else value


def _owner_map(body):
    by_id, by_uuid, retired = {}, {}, set()
    remaining = MAX_FIELDS
    for token in tokens(body):
        if token.tag == 1:
            if token.wire != 2:
                raise ValueError("invalid calculation owner map entry")
            fields = singular(token.value, {1: 0, 2: 2})
            key = required(fields, 1)
            identity = uuid_from_words(required(fields, 2))
            _put(by_id, key, identity)
            if identity is not None:
                _put(by_uuid, identity, key)
        elif token.tag == 2:
            if token.wire == 0:
                retired.add(token.value)
            elif token.wire == 2:
                pos = 0
                while pos < len(token.value):
                    remaining -= 1
                    if remaining < 0:
                        raise ValueError("too many unregistered calculation owners")
                    number, pos = varint(token.value, pos)
                    retired.add(number)
            else:
                raise ValueError("invalid unregistered owner number")
    return by_id, by_uuid, retired


def _dependencies(objects, data, *, require_targets):
    by_id, by_uuid = {}, {}
    seen = set()
    for ref in tokens(data):
        if ref.tag != 6:
            continue
        if ref.wire != 2:
            raise ValueError("invalid dependency owner reference")
        number = reference(ref.value)
        record = objects.get(number)
        if not record or record.type_id != 4008:
            if require_targets:
                raise ValueError(f"missing or ambiguous dependency owner {number}")
            continue
        if number in seen:
            raise ValueError("duplicate dependency owner reference")
        seen.add(number)
        fields = singular(record.payload, {1: 2, 2: 0, 11: 2, 12: 2})
        identity = uuid_from_pair(required(fields, 1))
        key = required(fields, 2)
        info = {"object": number, "member": record.member, "offset": record.offset}
        if 11 in fields:
            info["drawable"] = reference(fields[11].value)
        if 12 in fields:
            info["base"] = str(uuid_from_pair(fields[12].value))
        _put(by_id, key, (identity, info))
        _put(by_uuid, identity, key)
    return by_id, by_uuid


def _tables(objects):
    """A pivot data model can belong to the view's drawable via field 15."""
    models, drawables, pivots = {}, {}, {}
    for number, record in objects.items():
        if not record:
            continue
        if record.type_id == 6001:
            raw = required(singular(record.payload, {1: 2}), 1)
            identity = table_uuid(raw)
            if identity is not None:
                _put(models, str(identity), number)
        if record.type_id == 6000:
            fields = singular(record.payload, {2: 2, 15: 2})
            view = reference(required(fields, 2))
            drawables[number] = view
            if 15 in fields:
                _put(pivots, reference(fields[15].value), view)
    return models, drawables, pivots


def _placement(item, base, tables):
    models, drawables, pivots = tables
    model = item["model"]
    if base is None or models.get(str(base)) != model:
        return "ambiguous table identity"
    if item["role"] != "grid":
        if item.get("base") != str(base):
            return "missing or conflicting base"
    elif "drawable" in item:
        if drawables.get(item["drawable"]) != model:
            return "missing or conflicting drawable"
    else:
        view = pivots.get(model)
        if view is None or view == model or models.get(item.get("base")) != view:
            return "missing or conflicting view"
    return "found"


VOLATILE = {
    1: "time",
    2: "random",
    3: "locale",
    4: "sheet/table name",
    5: "remote data",
    7: "geometry",
}
RANGE_PREVIEW = 32


def _entries(data):
    for token in tokens(data):
        if token.tag == 1:
            if token.wire != 2:
                raise ValueError("invalid coordinate set entry")
            yield singular(token.value, {1: 0, 2: 2})


def coordinate_intervals(data, owner):
    """Yield owner, column and inclusive row bounds without expanding a set."""
    for column in _entries(data):
        number = required(column, 1)
        if number > 0xFFFFFFFF:
            raise ValueError("invalid column index")
        # TSCE.IndexSetArchive stores inclusive row intervals. Never expand
        # them, even when a set includes an entire column.
        for entry in tokens(required(column, 2)):
            if entry.tag != 1:
                continue
            if entry.wire != 2:
                raise ValueError("invalid row set entry")
            fields = singular(entry.value, {1: 0, 2: 0})
            first = required(fields, 1)
            last = fields[2].value if 2 in fields else first
            if first > last or last > 0x7FFFFFFF:
                raise ValueError("invalid row interval")
            yield owner, number, first, last


def _ranges(tag, data, owner):
    if tag != 7:
        yield from coordinate_intervals(data, owner)
        return
    # Geometry stores an extra owner level. A target may belong to a
    # different grid, even when it has the same A1 address.
    for entry in _entries(data):
        target = required(entry, 1)
        if target > 0xFFFFFFFF:
            raise ValueError("invalid geometry owner")
        yield from coordinate_intervals(required(entry, 2), target)


def volatile_sets(record, owner):
    """Retain absent, empty and populated dependency sets separately."""
    wrapper = singular(record.payload, {6: 2}).get(6)
    if wrapper is None:
        return None
    base = record.offset + wrapper.end - len(wrapper.value)
    result = []
    for tag, field in singular(wrapper.value, dict.fromkeys(VOLATILE, 2)).items():
        preview = []
        count = 0
        for target, column, first, last in _ranges(tag, field.value, owner):
            count += 1
            if count > MAX_FIELDS:
                raise ValueError("too many volatile ranges")
            if count <= RANGE_PREVIEW:
                span = address(first, column)
                if first != last:
                    span += ":" + address(last, column)
                preview.append({"owner": target, "range": span})
        result.append(
            {
                "tag": tag,
                "kind": VOLATILE[tag],
                "offset": base + field.start,
                "length": len(field.value),
                "count": count,
                "ranges": preview,
            }
        )
    return result


def describe_volatile(groups):
    if groups is None:
        return "volatile field absent"
    parts = []
    for group in groups:
        spans = [f"{v['owner']}!{v['range']}" for v in group["ranges"]]
        if group["count"] > len(spans):
            spans.append(f"+{group['count'] - len(spans)} more")
        ranges = ", ".join(spans) or "no ranges"
        parts.append(f"#{group['tag']} {group['kind']} @{group['offset']} {ranges}")
    return " | ".join(parts) or "no known volatile sets"


def owner_directory(objects, app, *, require_targets=False):
    """Index the rooted owner map and dependency objects in both directions."""
    data = tracker(objects, app)
    directory = singular(data, {3: 2})
    if 3 not in directory:
        raise ValueError("no rooted calculation owner map")
    ids, identities, retired = _owner_map(directory[3].value)
    deps, reverse = _dependencies(objects, data, require_targets=require_targets)
    return ids, identities, retired, deps, reverse


# Observed type 4008 owner kinds. These classify a record, never identify it.
OWNER_KINDS = {
    1: "table grid",
    2: "chart",
    3: "conditional styles",
    4: "hidden rows",
    5: "merges",
    6: "sort-rule references",
    7: "named references",
    8: "grouping",
    9: "summary aggregates",
    10: "pencil annotations",
    11: "hidden columns",
    12: "spill",
    17: "pivot",
    35: "haunted owner",
    100: "pivot data grid",
    200: "header names",
    205: "pivot grouping",
    206: "pivot grouping",
}


def _base_relation(uid, base, kind):
    """Compare the little-endian halves without assuming a carry rule."""
    low = int.from_bytes(base.bytes[:8], "little") + kind
    if low >= 1 << 64:
        return "overflow"
    if uid.bytes == low.to_bytes(8, "little") + base.bytes[8:]:
        return "base + kind"
    return "different"


def engine_owners(records, app, *, volatile=False):
    """Report the engine directory, including non-table and retired owners."""
    objects = object_index(records)
    ids, identities, retired, deps, reverse = owner_directory(
        objects, app, require_targets=True
    )
    for key in sorted(ids.keys() | retired | deps.keys()):
        uid = ids.get(key)
        row = {"owner": key, "uuid": str(uid) if uid else None}
        if key in retired:
            row["status"] = "unregistered"
        elif key not in ids:
            row["status"] = "unmapped"
        elif uid is None or identities.get(uid) != key:
            row["status"] = "ambiguous owner map"
        elif key not in deps and uid not in reverse:
            row["status"] = "no dependency record"
        elif not deps.get(key) or reverse.get(uid) != key or deps[key][0] != uid:
            row["status"] = "conflicting dependency"
        else:
            row.update(deps[key][1])
            row["status"] = "found"
            obj = objects[row["object"]]
            fields = singular(obj.payload, {3: 0})
            if 3 in fields:
                kind = fields[3].value
                if kind > 0xFFFFFFFF:
                    raise ValueError(f"invalid owner kind for {key}")
                row["owner_kind"] = kind
                row["role"] = OWNER_KINDS.get(kind, "unknown")
                if "base" in row:
                    base = UUID(row["base"])
                    row["relation"] = _base_relation(uid, base, kind)
                    number = identities.get(base)
                    if number not in retired and ids.get(number) == base:
                        row["base_owner"] = number
            if "drawable" in row:
                target = objects.get(row["drawable"])
                row["drawable_type"] = target.type_id if target else None
            if volatile:
                row["volatile"] = volatile_sets(obj, key)
        yield row


def describe_owner(row):
    label = f"owner {row['owner']} {row['uuid'] or '?'}"
    if row["status"] != "found":
        return f"{label} ({row['status']})"
    if "owner_kind" in row:
        label += f"  kind {row['owner_kind']} ({row['role']})"
    if "base" in row:
        base = f"owner {row['base_owner']}" if "base_owner" in row else row["base"]
        label += f"  base {base}"
        if "relation" in row:
            label += f" ({row['relation']})"
    if "drawable" in row:
        label += f"  drawable {row['drawable']}/{row['drawable_type'] or '?'}"
    label += f"  {row['object']}/4008 {row['member']!r} @{row['offset']}"
    if "volatile" in row:
        label += "  " + describe_volatile(row["volatile"])
    return label


def table_owners(records, app, model_id=None, *, volatile=False):
    """Report identity matches only when both directions of each join agree."""
    objects = object_index(records)
    ids, identities, retired, deps, reverse = owner_directory(objects, app)
    tables = _tables(objects)
    layout = {path[0]: 2 for path, _, _ in ROLES}
    for model in records:
        if (
            model.type_id != 6001
            or model_id is not None
            and model.identifier != model_id
        ):
            continue
        if objects.get(model.identifier) is not model:
            raise ValueError("missing or ambiguous table model ID")
        fields = singular(model.payload, layout)
        base = table_uuid(required(fields, 1))
        for path, role, decode in ROLES:
            if path[0] not in fields:
                continue
            body = fields[path[0]].value
            if len(path) == 2:
                body = required(singular(body, {path[1]: 2}), path[1])
            identity = decode(body)
            item = {
                "model": model.identifier,
                "role": role,
                "path": list(path),
                "uuid": str(identity) if identity else None,
            }
            key = identities.get(identity)
            if identity is None:
                item["status"] = "unresolved UUID"
            elif identity not in identities:
                item["status"] = "unmapped"
            elif key is None or ids.get(key) != identity:
                item["status"] = "ambiguous owner map"
            elif key in retired:
                item["status"] = "unregistered"
            elif key not in deps and identity not in reverse:
                item["status"] = "no dependency record"
            elif (
                not deps.get(key)
                or reverse.get(identity) != key
                or deps[key][0] != identity
            ):
                item["status"] = "conflicting dependency"
            else:
                item.update(deps[key][1])
                item["status"] = _placement(item, base, tables)
                if volatile and item["status"] == "found":
                    item["volatile"] = volatile_sets(objects[item["object"]], key)
            if key is not None:
                item["owner"] = key
            yield item
