"""Per-application presence and value counts for fields of complete messages."""

from __future__ import annotations

from collections import Counter, defaultdict

from .wire import signed


class Counts:
    """Keep just counts. Enum buckets are bounded by the schema's values."""

    def __init__(self):
        self.present = self.occurrences = self.wrong_wire = 0
        self.items = self.packed = self.empty = self.zero = 0
        self.codes = Counter()

    def observe(self, field, value, enums):
        self.items += 1
        kind = field.kind
        if kind in ("message", "bytes", "string"):
            self.empty += not value
        elif kind == "enum":
            code = signed(value, 32)
            self.codes[code if code in enums[field.type] else None] += 1
        elif isinstance(value, bytes):
            # Floating-point -0 also represents a zero value.
            if kind in ("float", "double"):
                self.zero += not any(value[:-1]) and value[-1] in (0, 128)
            else:
                self.zero += not any(value)
        else:
            self.zero += value == 0

    def describe(self, schema, field, total):
        row = {
            "messages": total,
            "present": self.present,
            "omitted": total - self.present,
            "occurrences": self.occurrences,
            "items": self.items,
        }
        if self.wrong_wire:
            row["wrong_wire"] = self.wrong_wire
        if field.packable:
            row["packed"] = self.packed
        if field.kind in ("message", "bytes", "string"):
            row["empty"] = self.empty
        elif field.kind == "bool":
            row.update(false=self.zero, true=self.items - self.zero)
        elif field.kind == "enum":
            labels = defaultdict(list)
            for number, label in schema.enums[field.type].values:
                labels[number].append(label)
            row["codes"] = [
                {
                    "number": code,
                    "name": " / ".join(labels[code]),
                    "count": self.codes[code],
                }
                for code in sorted(c for c in self.codes if c is not None)
            ]
            if self.codes[None]:
                row["unknown_codes"] = self.codes[None]
        else:
            row["zero"] = self.zero
        return row


class Observations:
    def __init__(self):
        self.messages = defaultdict(Counter)
        self.by_app = defaultdict(lambda: defaultdict(Counts))

    def describe(self, schema, name, tag):
        field = schema.messages[name].fields[tag]
        return {
            app: self.by_app[app][name, tag].describe(schema, field, counts[name])
            for app, counts in sorted(self.messages.items())
            if counts[name]
        }


def describe_observations(data):
    for app, row in data.items():
        parts = [f"{app} {row['present']}/{row['messages']} present"]
        for key in (
            "items",
            "packed",
            "empty",
            "false",
            "true",
            "zero",
            "wrong_wire",
            "unknown_codes",
        ):
            if key in row:
                parts.append(f"{row[key]} {key.replace('_', ' ')}")
        parts.extend(
            f"{e['number']} {e['name']} × {e['count']}" for e in row.get("codes", [])
        )
        yield "  ".join(parts)
