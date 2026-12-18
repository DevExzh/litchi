"""Compare the modern table merge formula store with its calculation records."""

from __future__ import annotations

from collections import Counter, defaultdict

from .archive import object_index
from .cells import address, required, singular
from .dependencies import dependencies
from .diagnostics import calculation_engine, uuid_from_pair
from .owners import coordinate_intervals, table_owners, uuid_from_words
from .wire import MAX_FIELDS, repeated_messages


def _axis(data, size):
    fields = singular(data, {1: 0, 2: 0})
    first = required(fields, 1)
    last = fields[2].value if 2 in fields else first
    if not first <= last < size <= 0xFFFFFFFF:
        raise ValueError("merge extent outside the table")
    return first, last


def _extent(formula, table, rows, columns):
    array = required(singular(formula, {1: 2}), 1)
    nodes = repeated_messages(array, 1)
    span, function = next(nodes, None), next(nodes, None)
    if not span or not function or next(nodes, None):
        raise ValueError("expected a range and a function in the merge formula")
    call = singular(function.value, {1: 0, 2: 0, 3: 0})
    if tuple(required(call, i) for i in (1, 2, 3)) != (16, 168, 1):
        raise ValueError("expected one argument to SUM in the merge formula")
    node = singular(span.value, {1: 0, 28: 2, 33: 2, 40: 2})
    target = required(singular(required(node, 28), {1: 2}), 1)
    uid = uuid_from_words(target)
    if required(node, 1) != 67 or not uid or str(uid) != table:
        raise ValueError("merge range does not identify its table")
    sticky = singular(required(node, 33), {1: 0, 2: 0, 3: 0, 4: 0})
    tract = singular(required(node, 40), {1: 2, 2: 2, 3: 2, 4: 2, 5: 0})
    if (
        1 in tract
        or 2 in tract
        or (5 in tract and tract[5].value != 1)
        or any(required(sticky, i) != 1 for i in range(1, 5))
    ):
        raise ValueError("unsupported merge range flags or relative bounds")
    left, right = _axis(required(tract, 3), columns)
    top, bottom = _axis(required(tract, 4), rows)
    if left == right and top == bottom:
        raise ValueError("a merge must cover multiple cells")
    return f"{address(top, left)}:{address(bottom, right)}"


def _formulas(model, table):
    fields = singular(model.payload, {6: 0, 7: 0, 47: 2})
    merge = fields[47]
    owner = singular(merge.value, {2: 2})
    if 2 not in owner:
        return None, []
    store = owner[2]
    base = model.offset + merge.end - len(merge.value) + store.end - len(store.value)
    cursor = required(singular(store.value, {2: 0}), 2)
    if cursor > 0xFFFFFFFF:
        raise ValueError("invalid next merge index")
    formulas = []
    seen = set()
    for pair in repeated_messages(store.value, 3):
        entry = singular(pair.value, {1: 0, 2: 2})
        index = required(entry, 1)
        if index >= cursor or index in seen:
            raise ValueError("duplicate or out-of-sequence merge index")
        seen.add(index)
        extent = _extent(
            required(entry, 2), table, required(fields, 6), required(fields, 7)
        )
        formulas.append(
            {
                "index": index,
                "host": address(0, index),
                "range": extent,
                "offset": base + pair.start,
                "length": pair.end - pair.start,
            }
        )
    return cursor, formulas


def _block(data, tag):
    fields = singular(data, {tag: 2})
    return fields[tag].value if tag in fields else b""


def _forward(record):
    # The owner lists the UUIDs its formulas reference.
    for entry in repeated_messages(_block(record.payload, 14), 1):
        fields = singular(entry.value, {1: 2, 2: 2})
        uid = str(uuid_from_pair(required(fields, 1)))
        if 2 in fields:
            yield from coordinate_intervals(fields[2].value, uid)


def _reverse(engine, keys):
    # The engine groups referring hosts first by target UUID, then by owner.
    for entry in repeated_messages(_block(engine, 7), 1):
        fields = singular(entry.value, {1: 2, 3: 2})
        uid = str(uuid_from_pair(required(fields, 1)))
        for cell in repeated_messages(entry.value, 2):
            local = singular(cell.value, {1: 2, 2: 0})
            key = required(local, 2)
            if key in keys:
                point = singular(required(local, 1), {1: 5, 2: 0, 3: 0})
                if 1 in point:
                    raise ValueError("unsupported packed merge coordinate")
                row = required(point, 3)
                yield key, (uid, required(point, 2), row, row)
        if 3 in fields:
            for group in repeated_messages(fields[3].value, 1):
                owner = singular(group.value, {1: 0, 2: 2})
                key = required(owner, 1)
                if key in keys:
                    for item in coordinate_intervals(required(owner, 2), uid):
                        yield key, item


def _check_dependencies(formulas, grid, rows):
    expected = {formula["host"]: formula["range"] for formula in formulas}
    problems = set()
    counts = Counter()
    for row in rows:
        host, kind, storage = row["host"], row["kind"], row["storage"]
        if host not in expected:
            problems.add(f"{host} has dependencies without a merge formula")
            continue
        counts[host, kind, storage] += 1
        inputs = [{"owner": grid, "range": expected[host]}] if kind == "range" else []
        if row["inputs"] != inputs or row["copies"] == "conflict":
            problems.add(f"{host} has conflicting {storage} {kind} dependencies")
    for host in expected:
        for kind in ("cell", "range"):
            for storage in ("inline", "tile"):
                count = counts[host, kind, storage]
                if count != 1:
                    problems.add(f"{host} has {count} {storage} {kind} records")
    return sorted(problems)


def merges(records, app, model_id=None):
    """Inspect modern merge stores, including empty stores and stale copies."""
    objects = object_index(records)
    models = defaultdict(dict)
    keys = set()
    for item in table_owners(records, app, model_id):
        role = item["role"]
        if role in ("grid", "merges"):
            models[item["model"]][role] = item
        if role == "merges" and item["status"] == "found":
            keys.add(item["owner"])

    inputs = defaultdict(list)
    reverse = defaultdict(Counter)
    remaining = MAX_FIELDS
    if keys:
        for row in dependencies(records, app, selected_owners=keys):
            inputs[row["owner"]].append(row)
        engine = calculation_engine(objects, app)
        for key, item in _reverse(engine, keys):
            remaining -= 1
            if remaining < 0:
                raise ValueError("too many merge UUID references")
            reverse[key][item] += 1

    for number, roles in models.items():
        if "merges" not in roles:
            continue
        model = objects[number]
        grid, owner = roles["grid"], roles["merges"]
        cursor, formulas = _formulas(model, grid["uuid"])
        remaining -= len(formulas)
        if remaining < 0:
            raise ValueError("too many merge formulas")
        key = owner.get("owner")
        problems = [
            f"{role} {row['status']}"
            for role, row in roles.items()
            if row["status"] != "found"
        ]
        links = "unresolved"
        if not problems:
            record = objects[owner["object"]]
            if required(singular(record.payload, {3: 0}), 3) != 5:
                problems.append("unexpected merge owner kind")
            problems.extend(_check_dependencies(formulas, grid["owner"], inputs[key]))
            targets = Counter()
            for target in _forward(record):
                remaining -= 1
                if remaining < 0:
                    raise ValueError("too many merge UUID references")
                targets[target] += 1
            links = "absent"
            if targets or reverse[key]:
                expected = Counter((grid["uuid"], f["index"], 0, 0) for f in formulas)
                links = "match" if expected == targets == reverse[key] else "conflict"
                if links == "conflict":
                    problems.append("UUID references disagree with the merge store")
        yield {
            "model": number,
            "member": model.member,
            "grid": grid.get("owner"),
            "owner": key,
            "owner_object": owner.get("object"),
            "next_index": cursor,
            "formulas": formulas,
            "uuid_links": links,
            "issues": problems,
        }


def describe_merges(item):
    entries = ", ".join(
        f"{f['host']} → {f['range']} @{f['offset']}+{f['length']}"
        for f in item["formulas"]
    )
    if not entries:
        entries = "empty" if item["next_index"] is not None else "no store"
    status = ", ".join(item["issues"]) or "consistent"
    return (
        f"{item['model']} {item['member']!r} grid {item['grid']} merge owner {item['owner']} "
        f"next {item['next_index']}  {entries}  UUID links {item['uuid_links']}  {status}"
    )
