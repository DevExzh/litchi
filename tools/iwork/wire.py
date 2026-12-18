"""Loss-aware protobuf wire reader. Retain ordering, duplicates and unknown fields."""

from __future__ import annotations

import hashlib
import json
import struct
from collections import Counter
from collections.abc import Iterator
from dataclasses import dataclass

from .schema import Field, Schema

MAX_FIELDS = 250_000


def varint(data: bytes, start: int) -> tuple[int, int]:
    result = 0
    for i in range(10):
        pos = start + i
        if pos >= len(data):
            raise ValueError(f"truncated varint at {start}")
        byte = data[pos]
        if i == 9 and byte > 1:
            raise ValueError(f"varint overflow at {start}")
        result |= (byte & 127) << (7 * i)
        if byte < 128:
            return result, pos + 1
    raise ValueError(f"unterminated varint at {start}")


def take(data: bytes, start: int, size: int) -> tuple[bytes, int]:
    end = start + size
    if end > len(data):
        raise ValueError(
            f"need {size} bytes at {start}, only {len(data) - start} remain"
        )
    return data[start:end], end


def element(data: bytes, start: int, wire: int) -> tuple[int | bytes, int]:
    if wire == 0:
        return varint(data, start)
    if wire == 2:
        size, start = varint(data, start)
        return take(data, start, size)
    if wire in (1, 5):
        return take(data, start, 8 if wire == 1 else 4)
    raise ValueError(f"unsupported wire type {wire} at {start}")


@dataclass
class Token:
    tag: int
    wire: int
    value: int | bytes
    start: int
    end: int


def tokens(data: bytes) -> Iterator[Token]:
    pos = 0
    count = 0
    while pos < len(data):
        count += 1
        if count > MAX_FIELDS:
            raise ValueError("too many protobuf fields")
        start = pos
        key, pos = varint(data, pos)
        tag, wire = divmod(key, 8)
        if not 0 < tag < 1 << 29:
            raise ValueError(f"invalid field number {tag} at {start}")
        value, pos = element(data, pos, wire)
        yield Token(tag, wire, value, start, pos)


def repeated_messages(data: bytes, tag: int) -> Iterator[Token]:
    for token in tokens(data):
        if token.tag == tag:
            if token.wire != 2:
                raise ValueError(f"expected a message at tag {tag}")
            yield token


def repeated_uint32(data: bytes, tag: int, *, limit: int = MAX_FIELDS) -> list[int]:
    """Bound the expanded count for both encodings of repeated uint32."""
    limit = min(limit, MAX_FIELDS)
    result = []
    for token in tokens(data):
        if token.tag != tag:
            continue
        if token.wire == 0:
            result.append(token.value)
        elif token.wire == 2:
            pos = 0
            while pos < len(token.value):
                if len(result) >= limit:
                    raise ValueError("too many repeated integers")
                value, pos = varint(token.value, pos)
                result.append(value)
        else:
            raise ValueError("expected a repeated integer")
        if len(result) > limit:
            raise ValueError("too many repeated integers")
    if any(value > 0xFFFFFFFF for value in result):
        raise ValueError("integer exceeds uint32")
    return result


def blob(data: bytes) -> str:
    if len(data) <= 32:
        return f"hex[{len(data)}] {data.hex()}"
    return (
        f"hex[{len(data)}] {data[:16].hex()}… sha256={hashlib.sha256(data).hexdigest()}"
    )


def signed(value: int, bits: int) -> int:
    sign = 1 << (bits - 1)
    return ((value + sign) & (2 * sign - 1)) - sign


def scalar(schema: Schema, item: Field, value: bytes | int) -> str:
    kind = item.kind
    if isinstance(value, bytes):
        if kind == "string":
            try:
                text = value.decode("utf-8")
            except UnicodeDecodeError:
                return "invalid UTF-8 " + blob(value)
            if len(text) > 256:
                return json.dumps(text[:256], ensure_ascii=False) + "… " + blob(value)
            return json.dumps(text, ensure_ascii=False)
        if kind == "bytes":
            return blob(value)
        formats = {
            "float": "f",
            "double": "d",
            "fixed32": "I",
            "fixed64": "Q",
            "sfixed32": "i",
            "sfixed64": "q",
        }
        return str(struct.unpack("<" + formats[kind], value)[0])
    if item.name == "AST_function_node_index" and value in schema.functions:
        return f"{value} ({schema.functions[value]})"
    if kind == "enum":
        number = signed(value, 32)
        names = [key for n, key in schema.enums[item.type].values if n == number]
        return f"{number} ({' / '.join(names) or 'unrecognized'})"
    if kind == "bool":
        return {0: "false", 1: "true"}.get(value, f"true (raw {value})")
    if kind in {"sint32", "sint64"}:
        return str((value >> 1) ^ -(value & 1))
    if kind in {"int32", "int64"}:
        return str(signed(value, int(kind[3:])))
    return str(value)


@dataclass
class Leaf:
    path: str
    offset: int
    size: int
    wire: int
    value: str


def fields(schema: Schema, name: str | None, data: bytes, offset: int, depth: int = 16):
    """Descend by declaration only. Retain the owner type of every terminal field."""
    remaining = MAX_FIELDS
    budget = 256 << 20

    def walk(scope, body, base, prefix, left):
        nonlocal remaining, budget
        budget -= len(body)
        if budget < 0:
            raise ValueError("nested messages exceed traversal limit")
        message = schema.messages.get(scope)
        counts = Counter()
        for token in tokens(body):
            remaining -= 1
            if remaining < 0:
                raise ValueError("too many nested fields")
            tag, wire, value = token.tag, token.wire, token.value
            item = message.fields.get(tag) if message else None
            label = item.name if item else "unknown"
            path = f"{prefix}.{label}#{tag}[{counts[tag]}]"
            counts[tag] += 1
            if item and item.kind == "message" and wire == 2 and left and value:
                nested = base + token.end - len(value)
                yield from walk(item.type, value, nested, path, left - 1)
                continue
            yield scope, path, item, token, base

    yield from walk(name, data, offset, name or "opaque", depth)


def leaves(
    schema: Schema, name: str | None, data: bytes, offset: int, depth: int = 16
) -> Iterator[Leaf]:
    """Keep offsets in the decompressed member, even inside packed fields."""
    remaining = MAX_FIELDS
    for _, path, item, token, base in fields(schema, name, data, offset, depth):
        remaining -= 1
        if remaining < 0:
            raise ValueError("too many leaves")
        start = base + token.start
        size = token.end - token.start
        wire, value = token.wire, token.value
        if item and item.packable and wire == 2:
            pos = 0
            if not value:
                yield Leaf(path, start, size, wire, "empty packed field")
            while pos < len(value):
                remaining -= 1
                if remaining < 0:
                    raise ValueError("too many packed elements")
                v, end = element(value, pos, item.wire)
                at = base + token.end - len(value) + pos
                yield Leaf(
                    f"{path}+{pos}", at, end - pos, item.wire, scalar(schema, item, v)
                )
                pos = end
            continue
        if not item or item.wire != wire:
            reason = f"unexpected wire {wire} " if item else ""
            text = reason + (str(value) if wire == 0 else blob(value))
        elif item.kind == "message":
            text = "{}" if not value else blob(value)
        else:
            text = scalar(schema, item, value)
        yield Leaf(path, start, size, wire, text)
