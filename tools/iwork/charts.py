"""Trace chart text roles to paragraph style slots and the bytes of each point size."""

from __future__ import annotations

import math
import struct
from collections import defaultdict

from .archive import MAX_BYTES, object_index
from .cells import required, singular
from .lists import reference
from .wire import MAX_FIELDS, repeated_messages, varint

# TSCH.ChartArchive → style wrapper. Axis and theme positions are significant.
STYLES = {
    9: ("chart", 5022),
    11: ("legend", 5024),
    13: ("value_axis", 5026),
    15: ("category_axis", 5026),
    17: ("theme_series", 5028),
    18: ("private_series", 5028),
}

# Only paragraph style indices in the wrapper's "current" extension.
INDICES = {
    5022: {20: "title", 21: "dataset_name", 30: "summary_label"},
    5024: {2: "label"},
    5026: {
        6: "category_label",
        7: "default_label",
        8: "value_label",
        38: "category_title",
        39: "default_title",
        40: "value_title",
    },
    5028: {
        18: "area_label",
        19: "bar_label",
        20: "default_label",
        21: "line_label",
        22: "mixed_label",
        23: "pie_label",
        25: "area_outside_label",
        26: "bar_outside_label",
        27: "default_outside_label",
        28: "mixed_outside_label",
        29: "pie_outside_label",
        82: "trendline_equation",
        84: "trendline_r_squared",
        152: "donut_label",
        153: "donut_outside_label",
        167: "radar_label",
        168: "radar_outside_label",
    },
}


def style_refs(chart):
    optional = singular(chart, {9: 2, 11: 2, 18: 2})
    for tag in (9, 11):
        if tag in optional:
            yield tag, 0, reference(optional[tag].value)
    for tag in (13, 15, 17):
        for pos, item in enumerate(repeated_messages(chart, tag)):
            yield tag, pos, reference(item.value)
    if 18 in optional:
        data = optional[18].value
        count = required(singular(data, {1: 0}), 1)
        if count >= 1 << 32:
            raise ValueError("invalid private series count")
        seen = set()
        for item in repeated_messages(data, 2):
            fields = singular(item.value, {1: 0, 2: 2})
            pos = required(fields, 1)
            if pos >= count or pos in seen:
                raise ValueError(f"invalid private series position {pos}")
            seen.add(pos)
            yield 18, pos, reference(required(fields, 2))


def contents(start, token):
    """Offset after the key and length, including non-minimal varints."""
    return start + token.end - len(token.value)


def integer(start, data, token):
    _, pos = varint(data, token.start)
    return token.value, start + pos


def paragraph_refs(record):
    outer = singular(record.payload, {10000: 2})
    chart = required(outer, 10000)
    start = contents(record.offset, outer[10000])
    slots = []
    for item in repeated_messages(chart, 20):
        fields = singular(item.value, {1: 0})
        required(fields, 1)
        slots.append(integer(contents(start, item), item.value, fields[1]))
    return chart, slots


def font_values(record, props):
    fields = singular(props.value, {1: 0, 2: 0, 3: 5, 4: 0, 5: 2})
    values = {}
    for tag in (1, 2, 4):
        if tag in fields and fields[tag].value > 1:
            raise ValueError(f"invalid chart font boolean {tag}")
    for tag, name in ((1, "bold"), (2, "italic")):
        if tag in fields:
            values[name] = bool(fields[tag].value)
    if 3 in fields:
        size = struct.unpack("<f", fields[3].value)[0]
        if not math.isfinite(size) or size <= 0:
            raise ValueError("invalid chart font size")
        start = contents(record.offset, props)
        values["size_pt"] = (size, start + fields[3].end - 4)
    if 4 in fields:
        if bool(fields[4].value) == (5 in fields):
            raise ValueError("chart font name disagrees with null marker")
        values["name"] = None
    if 5 in fields:
        values["name"] = fields[5].value.decode("utf-8")
    return values


def properties(record):
    tag = 11 if record.type_id == 2022 else 10000
    outer = singular(record.payload, {1: 2, tag: 2})
    if tag == 11:
        required(outer, 1)
    base = singular(outer[1].value if 1 in outer else b"", {3: 2})
    parent = reference(base[3].value) if 3 in base else None
    if tag not in outer:
        return parent, {}
    if tag == 11:
        return parent, font_values(record, outer[tag])
    layout = dict.fromkeys(INDICES[record.type_id], 0)
    fields = singular(outer[tag].value, layout)
    start = contents(record.offset, outer[tag])
    return parent, {
        key: integer(start, outer[tag].value, item) for key, item in fields.items()
    }


class Styles:
    """Resolve each property separately, caching shared ancestors by object ID."""

    def __init__(self, records):
        self.objects = object_index(records)
        self.resolved = {}
        self.remaining = MAX_FIELDS
        self.text = MAX_BYTES

    def account(self, text):
        self.text -= len(text)
        if self.text < 0:
            raise ValueError("too much chart font text")
        return text

    def resolve(self, identifier, kind):
        self.remaining -= 1
        if self.remaining < 0:
            raise ValueError("too many chart style references")
        pending = {}
        current = identifier
        while current is not None:
            record = self.objects.get(current)
            if record is None or record.type_id != kind:
                raise ValueError(f"expected a unique style {current} of type {kind}")
            if current in self.resolved:
                break
            if current in pending:
                raise ValueError(f"cycle in chart styles at {current}")
            parent, local = properties(record)
            pending[current] = {k: (v, current) for k, v in local.items()}
            current = parent
        inherited = self.resolved.get(current, {})
        for style in reversed(pending):
            inherited = {**inherited, **pending[style]}
            self.resolved[style] = inherited
        return self.resolved[identifier]

    def roles(self, chart, count):
        roles = defaultdict(list)
        for tag, position, style in style_refs(chart):
            group, kind = STYLES[tag]
            for key, ((slot, offset), source) in self.resolve(style, kind).items():
                self.remaining -= 1
                if self.remaining < 0:
                    raise ValueError("too many chart text roles")
                if slot >= count:
                    raise ValueError(
                        f"chart style {source} selects invalid slot {slot}"
                    )
                roles[slot].append(
                    {
                        "group": group,
                        "position": position,
                        "style": style,
                        "source": source,
                        "tag": key,
                        "index_member": self.account(self.objects[source].member),
                        "index_offset": offset,
                        "property": INDICES[kind][key],
                    }
                )
        return roles

    def font(self, style):
        data = self.resolve(style, 2022)
        info = {"sources": {key: source for key, (_, source) in data.items()}}
        for key, (value, source) in data.items():
            if key == "size_pt":
                value, offset = value
                member = self.objects[source].member
                info.update(size_member=self.account(member), size_offset=offset)
            elif key == "name" and value is not None:
                self.account(value)
            info[key] = value
        return info


def chart_fonts(records, chart_id=None):
    """Yield one row per paragraph slot, including repeated and unused styles."""
    styles = Styles(records)
    for record in records:
        if record.index or record.type_id != 5021:
            continue
        number = record.identifier
        if chart_id is not None and chart_id != number:
            continue
        if styles.objects.get(number) is not record:
            raise ValueError(f"missing or ambiguous chart ID {number}")
        chart, slots = paragraph_refs(record)
        roles = styles.roles(chart, len(slots))
        for index, (style, offset) in enumerate(slots):
            yield {
                "chart": number,
                "slot": index,
                "style": style,
                "reference_member": styles.account(record.member),
                "reference_offset": offset,
                "roles": roles[index],
                **styles.font(style),
            }


def describe_font(row):
    size = "size absent"
    if "size_pt" in row:
        size = f"{row['size_pt']} pt from {row['sources']['size_pt']} @{row['size_offset']}"
    roles = ", ".join(
        f"{item['group']}[{item['position']}].{item['property']}"
        for item in row["roles"]
    )
    return f"{row['chart']}[{row['slot']}] → {row['style']} {size} {roles}".rstrip()
