"""Associate calculation-engine errors and warnings with physical table cells."""

from __future__ import annotations

from collections import defaultdict
from uuid import UUID

from .cells import address, required, singular
from .lists import reference
from .wire import MAX_FIELDS, tokens

# Document type, embedded TSA.DocumentArchive field.
ROOTS = {"numbers": (1, 8), "keynote": (1, 3), "pages": (10000, 15)}


def _message(fields, tag):
    return fields[tag].value if tag in fields else b""


def calculation_engine(objects, app):
    """Follow the document's shared link to the saved calculation engine."""
    root = objects.get(1)
    if app not in ROOTS or not root or root.type_id != ROOTS[app][0]:
        return b""
    parent = ROOTS[app][1]
    document = singular(root.payload, {parent: 2})
    shared = singular(_message(document, parent), {4: 2})
    if 4 not in shared:
        return b""
    engine = objects.get(reference(shared[4].value))
    if engine and engine.type_id == 4000:
        return engine.payload
    return b""


def tracker(objects, app):
    return _message(singular(calculation_engine(objects, app), {2: 2}), 2)


def uuid_from_pair(data):
    pair = singular(data, {1: 0, 2: 0})
    return UUID(
        bytes=required(pair, 1).to_bytes(8, "little")
        + required(pair, 2).to_bytes(8, "little")
    )


def _address(data):
    axes = singular(data, {2: 0, 3: 0})
    if len(axes) != 2:
        return None
    column, row = axes[2].value, axes[3].value
    if max(column, row) >= 0xFFFFFFFF:
        return None
    return address(row, column)


def _entry(token, base):
    simple = token.tag == 1
    detail = singular(token.value, {1: 2, 2: 0 if simple else 2, 3: 2})
    cell = _address(required(detail, 1))
    result = {
        "entry": token.tag,
        "offset": base + token.start,
        "size": token.end - token.start,
    }
    if simple:
        result["flavor"] = required(detail, 2)
    else:
        if 2 in detail:
            result["error"] = required(singular(detail[2].value, {1: 0}), 1)
        warnings = []
        for warning in tokens(token.value):
            if warning.tag == 4:
                if warning.wire != 2:
                    raise ValueError("invalid warning envelope")
                warnings.append(required(singular(warning.value, {1: 0}), 1))
        if warnings:
            result["warnings"] = warnings
    # On a warning-only record, tag 3 can contain an unresolvable coordinate.
    # Only attribute a cause for an explicit propagated error.
    if 3 in detail and (result.get("flavor") == 2 or result.get("error") == 13):
        origin = singular(detail[3].value, {1: 2, 2: 0})
        cause = _address(required(origin, 1))
        if cause:
            result["cause"] = {"owner": required(origin, 2), "cell": cause}
    return cell, result


def table_diagnostics(objects, app):
    """Resolve modern rooted owners, preserving all records at the same address."""
    out = defaultdict(list)
    visited = set()
    table_ids = {}
    models = {}
    remaining = MAX_FIELDS
    for ref in tokens(tracker(objects, app)):
        if ref.tag != 6:
            continue
        if ref.wire != 2:
            raise ValueError("invalid dependency owner reference")
        number = reference(ref.value)
        owner = objects.get(number)
        if number in visited or not owner or owner.type_id != 4008:
            continue
        visited.add(number)
        fields = singular(owner.payload, {1: 2, 2: 0, 10: 2, 11: 2})
        if 11 not in fields or not _message(fields, 10):
            continue
        drawable = reference(fields[11].value)
        info = objects.get(drawable)
        if not info or info.type_id != 6000:
            continue
        if drawable not in models:
            models[drawable] = reference(required(singular(info.payload, {2: 2}), 2))
        model = objects.get(models[drawable])
        if not model or model.type_id != 6001:
            continue
        if model.identifier not in table_ids:
            raw_id = required(singular(model.payload, {1: 2}), 1)
            try:
                table_ids[model.identifier] = UUID(raw_id.decode("ascii"))
            except ValueError:
                table_ids[model.identifier] = None
        # A table drawable can host other calculation owners. Attribute only
        # errors belonging to the table's own UUID to its base grid.
        if table_ids[model.identifier] != uuid_from_pair(required(fields, 1)):
            continue
        errors = fields[10]
        base = owner.offset + errors.end - len(errors.value)
        for item in tokens(errors.value):
            if item.tag not in (1, 2):
                continue
            remaining -= 1
            if remaining < 0 or item.wire != 2:
                raise ValueError("too many or malformed cell diagnostics")
            cell, result = _entry(item, base)
            if cell:
                result.update(
                    object=number, owner=required(fields, 2), member=owner.member
                )
                out[model.identifier, cell].append(result)
    return out


def describe_diagnostic(item):
    parts = [f"owner={item['owner']}", f"object={item['object']}"]
    for key in ("flavor", "error", "warnings"):
        if key in item:
            parts.append(f"{key}={item[key]}")
    if "cause" in item:
        origin = item["cause"]
        parts.append(f"cause={origin['owner']}/{origin['cell']}")
    return "engine(" + ", ".join(parts) + ")"
