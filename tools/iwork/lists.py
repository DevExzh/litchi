"""Resolve packed cell keys in the owning model, including segmented data lists."""

from __future__ import annotations

from dataclasses import asdict
from itertools import islice

from .archive import object_index
from .cells import required, singular, stores
from .registry import lookup
from .wire import MAX_FIELDS, leaves, tokens

# Packed slot -> (DataStore tag, list type, ListEntry tag).
LISTS = {
    "string_id": (4, 1, 3),
    "rich_text_id": (17, 8, 9),
    "style_id": (5, 4, 4),
    "text_style_id": (5, 4, 4),
    "conditional_style_id": (18, 9, 4),
    "formula_id": (6, 3, 5),
    "control_id": (21, 12, 12),
    "error_id": (12, 5, 4),
    "comment_id": (19, 10, 10),
    **{
        f"{kind}_format_id": (22, 2, 6)
        for kind in ("number", "currency", "date", "duration", "text", "boolean")
    },
}
ENTRY = "TST.TableDataList.ListEntry"
MAX_PREVIEW = 32
INTERACTIONS = {4: "stepper", 5: "slider", 6: "rating", 7: "pop-up menu", 8: "checkbox"}


def reference(data):
    return required(singular(data, {1: 0}), 1)


def key_range(record):
    if record.type_id != 6201:
        return None
    info = singular(record.payload, {2: 2})
    pair = singular(required(info, 2), {1: 0, 2: 0})
    start = required(pair, 1)
    return range(start, start + required(pair, 2))


def preview(text):
    if len(text) > 256:
        return {"text": text[:256], "truncated": True}
    return {"text": text}


class DataLists:
    """Index by list ID first. Repeated keys across lists are ordinary."""

    def __init__(self, records, schema):
        self.schema = schema
        self.objects = object_index(records)
        self.lists = {}
        self.owners = {}
        self.entries = {}
        self.previews = {}
        self.menus = {}
        self.remaining = MAX_FIELDS
        for record in records:
            # A single ArchiveInfo can carry several 6005 payloads. Select
            # by list kind as well as owner, never by descriptor position.
            if record.type_id in (6005, 6201):
                kind = required(singular(record.payload, {1: 0}), 1)
                key = record.identifier, record.type_id, kind
                self.lists[key] = None if key in self.lists else record
        for model, data in stores(records):
            if self.objects.get(model.identifier) is not model:
                continue
            fields = singular(data, {tag: 2 for tag, _, _ in LISTS.values()})
            for tag, token in fields.items():
                self.owners[model.identifier, tag] = reference(token.value)

    def _index(self, number, kind):
        owner = self.lists.get((number, 6005, kind))
        if owner is None or not self.objects.get(number):
            return "missing or ambiguous list"
        sources = [owner]
        for token in tokens(owner.payload):
            if token.tag != 4:
                continue
            if token.wire != 2:
                raise ValueError("invalid segment reference")
            target = reference(token.value)
            segment = self.lists.get((target, 6201, kind))
            if segment is None or not self.objects.get(target):
                return "missing or ambiguous segment"
            sources.append(segment)
        result = {}
        for record in sources:
            interval = key_range(record)
            for token in tokens(record.payload):
                if token.tag != 3:
                    continue
                self.remaining -= 1
                if self.remaining < 0:
                    raise ValueError("too many data list entries")
                if token.wire != 2:
                    raise ValueError("invalid list entry")
                fields = singular(token.value, {1: 0, 2: 0})
                key = required(fields, 1)
                if interval is not None and key not in interval:
                    return "key outside segment"
                result[key] = None if key in result else (record, token)
        return result

    def _payload(self, record, token, tag, kind):
        if kind == 5:
            fields = singular(
                token.value, {2: 0, **{i: 2 for i in (3, 4, 5, 6, 8, 9, 10, 11, 12)}}
            )
            choices = fields.keys() - {2}
            if choices not in ({3}, {4}):
                return {"status": "missing or ambiguous formula error"}
            (tag,) = choices
            if tag == 4:
                link = singular(fields[4].value, {1: 0, 2: 0, 3: 0})
                if not required(link, 1) or 2 in link or 3 in link:
                    return {"status": "invalid formula error reference"}
        else:
            fields = singular(token.value, {2: 0, tag: 2})
        if tag not in fields:
            return {"status": "missing entry payload"}
        base = record.offset + token.end - len(token.value)
        item = fields[tag]
        start = base + item.end - len(item.value)
        out = {
            "status": "found",
            "entry_owner": record.identifier,
            "member": record.member,
            "message_index": record.index,
            "refcount": required(fields, 2),
            "entry_tag": tag,
            "offset": start,
            "size": len(item.value),
        }
        if tag == 3:
            out.update(preview(item.value.decode("utf-8")))
        elif tag in (4, 9, 10):
            number = reference(item.value)
            target = self.objects.get(number)
            out["target"] = number
            if target is None:
                out["status"] = "missing or ambiguous target"
            else:
                out["target_type"] = target.type_id
                out["target_name"] = lookup(target.type_id, None)
                if kind == 5:
                    if target.type_id == 2001:
                        out.update(preview(self._storage_text(target)))
                    else:
                        out["status"] = "unexpected formula error target"
                elif tag == 9 and target.type_id == 6218:
                    self._rich_text(target, out)
        else:
            message = self.schema.messages[ENTRY].fields[tag].type
            values = leaves(self.schema, message, item.value, start)
            out["fields"] = [asdict(leaf) for leaf in islice(values, MAX_PREVIEW)]
            if next(values, None):
                out["truncated"] = True
            if tag == 12:
                spec = singular(item.value, {1: 0, 6: 2})
                code = required(spec, 1)
                if code in INTERACTIONS:
                    out["interaction"] = INTERACTIONS[code]
                if code == 7:
                    if 6 not in spec:
                        out["menu"] = {"status": "missing menu reference"}
                    else:
                        out["menu"] = self._menu(reference(spec[6].value))
        return out

    def _menu(self, number):
        """Keep the ordered typed items separate from the cell's current value."""
        if number in self.menus:
            return self.menus[number]
        record = self.objects.get(number)
        if record is None:
            return {"target": number, "status": "missing or ambiguous menu"}
        if record.type_id != 6206:
            return {
                "target": number,
                "status": "unexpected menu type",
                "target_type": record.type_id,
            }
        menu = {
            "target": number,
            "target_type": record.type_id,
            "member": record.member,
            "status": "found",
            "items": [],
        }
        for token in tokens(record.payload):
            self.remaining -= 1
            if self.remaining < 0:
                raise ValueError("too many data list entries and menu fields")
            if token.tag not in (1, 2):
                continue
            if token.wire != 2:
                raise ValueError("invalid menu item")
            if len(menu["items"]) == MAX_PREVIEW:
                menu["truncated"] = True
                break
            fields = singular(token.value, {1: 0, 5: 2})
            kind = required(fields, 1)
            item = {
                "tag": token.tag,
                "kind": kind,
                "offset": record.offset + token.start,
                "size": token.end - token.start,
            }
            if kind == 5 and 5 in fields:
                string = singular(fields[5].value, {1: 2})
                item.update(preview(required(string, 1).decode("utf-8")))
            menu["items"].append(item)
        if len(self.menus) < 4096:
            self.menus[number] = menu
        return menu

    @staticmethod
    def _storage_text(storage):
        parts = []
        for item in tokens(storage.payload):
            if item.tag == 3:
                if item.wire != 2:
                    raise ValueError("invalid storage text")
                parts.append(item.value.decode("utf-8"))
        return "".join(parts)

    def _rich_text(self, target, out):
        fields = singular(target.payload, {1: 2, 2: 2})
        number = reference(required(fields, 1))
        out["storage"] = number
        storage = self.objects.get(number)
        if storage is None or storage.type_id != 2001:
            out["status"] = "missing or ambiguous text storage"
            return
        text = self._storage_text(storage)
        if 2 in fields:
            pair = singular(fields[2].value, {1: 0, 2: 0})
            start, length = required(pair, 1), required(pair, 2)
            raw = text.encode("utf-16-le")
            if (start + length) * 2 > len(raw):
                out["status"] = "invalid text range"
                return
            text = raw[start * 2 : (start + length) * 2].decode("utf-16-le")
        out.update(preview(text))

    def resolve(self, model, slot):
        tag, kind, payload = LISTS[slot["name"]]
        number = self.owners.get((model, tag))
        if number is None:
            return {"status": "missing or ambiguous owner", "store_tag": tag}
        key = slot["value"]
        identity = (number, kind, key)
        if identity in self.previews:
            return self.previews[identity]
        if (number, kind) not in self.entries:
            self.entries[number, kind] = self._index(number, kind)
        entries = self.entries[number, kind]
        result = {"store_tag": tag, "list": number, "list_type": kind, "key": key}
        if isinstance(entries, str):
            result["status"] = entries
        elif key not in entries:
            result["status"] = "missing key"
        elif entries[key] is None:
            result["status"] = "ambiguous key"
        else:
            record, token = entries[key]
            result.update(self._payload(record, token, payload, kind))
        if len(self.previews) < 4096:
            self.previews[identity] = result
        return result
