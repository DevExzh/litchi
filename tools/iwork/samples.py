"""Export and compare field values from the repository's iWork fixtures."""

from __future__ import annotations

import argparse
import json
import struct
import sys
import zipfile
from collections import defaultdict
from pathlib import Path

from .archive import MAX_BYTES, application, read
from .examples import native_examples
from .schema import ROOT, Schema, compile_descriptors

# Only the row arrays have a byte layout described in the cell record guide.
ROW_ARRAYS = {
    "TST.TileRowInfo.cell_offsets",
    "TST.TileRowInfo.cell_offsets_pre_bnc",
    "TST.TileRowInfo.cell_storage_buffer",
    "TST.TileRowInfo.cell_storage_buffer_pre_bnc",
}


def message_pool(descriptors):
    from google.protobuf import descriptor_pb2, descriptor_pool

    pool = descriptor_pool.DescriptorPool()
    pool.AddSerializedFile(descriptor_pb2.DESCRIPTOR.serialized_pb)
    pending = {file.name: file for file in descriptors.file}
    while pending:
        ready = [
            file
            for file in pending.values()
            if pending.keys().isdisjoint(file.dependency)
        ]
        if not ready:
            raise ValueError("cyclic iWork schema imports")
        for file in ready:
            pool.Add(file)
            del pending[file.name]
    return pool


class Omitted(Exception):
    """One field in this fragment has text or an opaque byte payload."""


def value_tree(message):
    """Keep present tags, explicit defaults, repeated values and exact float bits."""
    from google.protobuf.descriptor import FieldDescriptor as F

    def convert(field, value):
        kind = field.type
        if kind == F.TYPE_MESSAGE:
            return value_tree(value)
        if kind == F.TYPE_STRING:
            raise Omitted
        if kind == F.TYPE_BYTES:
            if field.full_name not in ROW_ARRAYS:
                raise Omitted
            return value.hex()
        if kind in (F.TYPE_FLOAT, F.TYPE_DOUBLE):
            return struct.pack("<f" if kind == F.TYPE_FLOAT else "<d", value).hex()
        if field.cpp_type in (F.CPPTYPE_INT64, F.CPPTYPE_UINT64):
            return str(value)
        return value

    fields = {}
    for field, item in message.ListFields():
        # Protobuf 4 exposes the label. Newer releases have is_repeated.
        repeated = (
            field.is_repeated
            if hasattr(field, "is_repeated")
            else field.label == F.LABEL_REPEATED
        )
        fields[str(field.number)] = (
            [convert(field, v) for v in item] if repeated else convert(field, item)
        )
    return fields


def fragment(pool, address, data):
    from google.protobuf import message_factory
    from google.protobuf.message import DecodeError

    name, tag = address.rsplit("#", 1)
    cls = message_factory.GetMessageClass(pool.FindMessageTypeByName(name))
    try:
        message = cls.FromString(data)
    except DecodeError as exc:
        raise ValueError(f"invalid example for {address}") from exc
    # A single occurrence may lack required siblings. Reject unaccounted
    # bytes at any nesting level before exporting the original encoding.
    message.DiscardUnknownFields()
    if message.SerializePartialToString() != data:
        return None
    try:
        tree = value_tree(message)
    except Omitted:
        return None
    if list(tree) != [tag]:
        raise ValueError(f"expected a single example of {address}")
    return tree


def export(pool, examples):
    groups = defaultdict(list)
    for address, sample in examples.items():
        groups[sample["source"]].append((address, sample))
    result = {}
    for source, locations in groups.items():
        path = ROOT / source
        records = list(read(path))
        app = path.parent.name if path.suffix == ".iwa" else application(records)
        index = {(r.member, r.identifier, r.index): r for r in records}
        for address, item in locations:
            record = index[item["member"], item["object"], item["message_index"]]
            if item["header"]:
                body, base = record.header, record.header_offset
            else:
                body, base = record.payload, record.offset
            start = item["offset"] - base
            end = start + item["size"]
            raw = body[start:end]
            if (
                not app
                or start < 0
                or end > len(body)
                or not raw.startswith(bytes.fromhex(item["hex"]))
            ):
                raise ValueError(f"example location changed for {address} in {source}")
            value = fragment(pool, address, raw)
            if value is not None:
                result[address] = {
                    "field": address,
                    "app": app,
                    "hex": raw.hex(),
                    "wire": item["wire"],
                    "value": value,
                }
    return result


def encode(value):
    return json.dumps(value, sort_keys=True, separators=(",", ":"), allow_nan=False)


def unique_keys(pairs):
    result = dict(pairs)
    if len(result) != len(pairs):
        raise ValueError("duplicate JSON key")
    return result


def compare(expected, path):
    pending = set(expected)
    with path.open("rb") as stream:
        remaining = MAX_BYTES
        while line := stream.readline(remaining + 1):
            remaining -= len(line)
            if remaining < 0:
                raise ValueError("reader results exceed the input size limit")
            row = json.loads(line, object_pairs_hook=unique_keys)
            if (
                not isinstance(row, dict)
                or not isinstance(row.get("field"), str)
                or "value" not in row
            ):
                raise ValueError("each result needs a field identifier and a value")
            key = row["field"]
            if key not in pending:
                raise ValueError(f"unexpected or duplicate result for {key}")
            if encode(row["value"]) != encode(expected[key]["value"]):
                raise ValueError(f"different value for {key}")
            pending.remove(key)
    if pending:
        raise ValueError(f"missing result for {min(pending)}")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "path", type=Path, help="new output file, or reader results with --check"
    )
    actions = parser.add_mutually_exclusive_group()
    actions.add_argument(
        "--check", action="store_true", help="compare decoded JSON Lines by field"
    )
    actions.add_argument(
        "--descriptors", action="store_true", help="export a protobuf FileDescriptorSet"
    )
    args = parser.parse_args(argv)
    try:
        descriptors = compile_descriptors()
        if args.descriptors:
            data = descriptors.SerializeToString(deterministic=True)
        else:
            schema = Schema.from_descriptors(descriptors)
            rows = export(message_pool(descriptors), native_examples(schema))
            if args.check:
                compare(rows, args.path)
                print(f"{len(rows)} field values matched")
                return 0
            data = "".join(encode(rows[key]) + "\n" for key in sorted(rows)).encode()
        with args.path.open("xb") as stream:
            stream.write(data)
    except (
        ImportError,
        KeyError,
        OSError,
        RuntimeError,
        ValueError,
        zipfile.BadZipFile,
    ) as exc:
        print(f"iwork: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
