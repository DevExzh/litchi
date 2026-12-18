"""Count physical field occurrences and identify deviations from the local schemas."""

from __future__ import annotations

from collections import Counter

from .observations import Observations, describe_observations
from .registry import lookup
from .wire import MAX_FIELDS, element, scalar, signed, tokens

# Bound distinct diagnostics even across many files. Counts of known fields
# are already bounded by the descriptor set.
MAX_ISSUES = 16_384
MAX_DEPTH = 32
MALFORMED = frozenset({"wrong_wire", "invalid_utf8", "missing_required"})


class Inventory:
    """A corpus summary without retaining any payloads or extracted strings."""

    def __init__(self, schema, *, collect_examples=False, observations=False):
        self.schema = schema
        self.required = {
            name: {
                tag
                for tag, field in message.fields.items()
                if field.label == "required"
            }
            for name, message in schema.messages.items()
        }
        self.enums = {
            name: {number for number, _ in enum.values}
            for name, enum in schema.enums.items()
        }
        self.packages = Counter()
        self.records = 0
        self.headers = 0
        self.decoded = 0
        self.fields = Counter()
        self.issues = Counter()
        self.examples = {}
        self.collect_examples = collect_examples
        self.field_examples = {}
        self.observations = Observations() if observations else None

    def add(self, records, app):
        self.packages[app or "detached"] += 1
        file_number = sum(self.packages.values())
        for record in records:
            self.records += 1
            location = {
                "source": file_number,
                "member": record.member,
                "object": record.identifier,
                "message_index": record.index,
            }
            if not record.index:
                self.headers += 1
                self._walk(
                    "TSP.ArchiveInfo",
                    record.header,
                    record.header_offset,
                    location,
                    app=app,
                )
            name = lookup(record.schema_type, app)
            if name is None:
                self._issue(
                    location,
                    record.offset,
                    "unknown_type",
                    app or "detached",
                    None,
                    record.type_id,
                )
                continue
            self._walk(
                name,
                record.payload,
                record.offset,
                location,
                partial=record.base_type is not None,
                app=app,
            )
            self.decoded += 1

    def _issue(self, location, offset, reason, name, tag, detail=None):
        key = (reason, name, tag, detail)
        if key not in self.issues:
            if len(self.issues) >= MAX_ISSUES:
                raise ValueError("too many distinct inventory issues")
            self.examples[key] = dict(location, offset=offset)
        self.issues[key] += 1

    def _walk(self, root, data, offset, location, partial=False, app=None):
        remaining = MAX_FIELDS
        budget = 256 << 20
        # Deltas only describe selected changes. Their other fields cannot
        # contribute evidence of omission, even on embedded messages.
        stats = self.observations if not partial else None
        app = app or "detached"
        counts = stats.by_app[app] if stats else None

        def check_enum(field, scalar, name, start):
            number = signed(scalar, 32)
            if number not in self.enums[field.type]:
                self._issue(location, start, "unknown_enum", name, field.number, number)

        def visit(name, body, base, depth):
            nonlocal remaining, budget
            budget -= len(body)
            if depth > MAX_DEPTH or budget < 0:
                raise ValueError("inventory traversal limit exceeded")
            message = self.schema.messages[name]
            missing = self.required[name].copy()
            if stats:
                stats.messages[app][name] += 1
                present = set()
            for token in tokens(body):
                remaining -= 1
                if remaining < 0:
                    raise ValueError("too many nested fields")
                tag, wire, value = token.tag, token.wire, token.value
                start = base + token.start
                field = message.fields.get(tag)
                if field is None:
                    self._issue(location, start, "unknown_tag", name, tag, wire)
                    continue
                missing.discard(tag)
                if counts is not None:
                    observed = counts[name, tag]
                    if tag not in present:
                        observed.present += 1
                        present.add(tag)
                if wire != field.wire and not (wire == 2 and field.packable):
                    if counts is not None:
                        observed.wrong_wire += 1
                    self._issue(location, start, "wrong_wire", name, tag, wire)
                    continue
                if counts is not None:
                    observed.occurrences += 1
                    if wire == 2 and field.packable:
                        observed.packed += 1
                    else:
                        observed.observe(field, value, self.enums)
                if (
                    self.collect_examples
                    and field.basis == "Native"
                    and (name, tag) not in self.field_examples
                ):
                    # Include the key and length for delimited fields. Keep
                    # strings, embedded messages and byte contents out of HTML.
                    end = token.end - len(value) if wire == 2 else token.end
                    self.field_examples[name, tag] = {
                        **location,
                        "header": root == "TSP.ArchiveInfo",
                        "offset": start,
                        "size": token.end - token.start,
                        "wire": wire,
                        "hex": body[token.start : end].hex(" "),
                        "value": None
                        if wire == 2
                        else scalar(self.schema, field, value),
                    }
                if wire == 2 and field.packable:
                    cursor = 0
                    while cursor < len(value):
                        remaining -= 1
                        if remaining < 0:
                            raise ValueError("too many packed elements")
                        number, end = element(value, cursor, field.wire)
                        if counts is not None:
                            observed.observe(field, number, self.enums)
                        if field.kind == "enum":
                            check_enum(
                                field,
                                number,
                                name,
                                base + token.end - len(value) + cursor,
                            )
                        cursor = end
                elif field.kind == "message":
                    visit(field.type, value, base + token.end - len(value), depth + 1)
                elif field.kind == "enum":
                    check_enum(field, value, name, start)
                elif field.kind == "string":
                    try:
                        value.decode("utf-8")
                    except UnicodeDecodeError:
                        self._issue(location, start, "invalid_utf8", name, tag)
                self.fields[name, tag] += 1
            # An incremental update can describe just a subset of a message.
            if not partial:
                for tag in sorted(missing):
                    self._issue(location, base, "missing_required", name, tag)

        visit(root, data, offset, 0)

    def rows(self, include_fields=False):
        basis = Counter(
            self.schema.messages[name].fields[tag].basis for name, tag in self.fields
        )
        yield {
            "kind": "summary",
            "inputs": dict(self.packages),
            "records": self.records,
            "headers": self.headers,
            "decoded": self.decoded,
            "occurrences": sum(self.fields.values()),
            "unique_fields": len(self.fields),
            "basis": dict(basis),
            "issues": sum(self.issues.values()),
        }
        for key, count in sorted(self.issues.items()):
            reason, name, tag, detail = key
            yield {
                "kind": "issue",
                "reason": reason,
                "owner": name,
                "tag": tag,
                "observed": detail,
                "count": count,
                "first": self.examples[key],
            }
        if include_fields:
            for (name, tag), count in sorted(self.fields.items()):
                field = self.schema.messages[name].fields[tag]
                row = {
                    "kind": "field",
                    "owner": name,
                    "tag": tag,
                    "name": field.name,
                    "type": field.type,
                    "basis": field.basis,
                    "count": count,
                }
                if self.observations:
                    row["observations"] = self.observations.describe(
                        self.schema, name, tag
                    )
                yield row


def describe_row(row):
    if row["kind"] == "summary":
        bases = ", ".join(
            f"{key} {value}" for key, value in sorted(row["basis"].items())
        )
        return (
            f"{sum(row['inputs'].values())} inputs, {row['headers']} headers, "
            f"{row['decoded']}/{row['records']} known payloads, "
            f"{row['occurrences']} occurrences, {row['unique_fields']} fields "
            f"({bases or 'none'}), {row['issues']} observations"
        )
    path = row["owner"]
    if row["tag"] is not None:
        path += f"#{row['tag']}"
    if row["kind"] == "field":
        label = (
            f"{row['count']:>8}  {row['basis']}  {path}  {row['type']} {row['name']}"
        )
        samples = describe_observations(row.get("observations", {}))
        return "\n          ".join([label, *samples])
    where = row["first"]
    value = row["observed"]
    detail = f" ({value})" if value is not None else ""
    return (
        f"{row['count']:>8}  {row['reason']}  {path}{detail}  "
        f"input {where['source']} {where['member']!r} object {where['object']} "
        f"message {where['message_index']} @{where['offset']}"
    )
