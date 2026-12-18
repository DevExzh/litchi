"""Exercise iWork field lookup and binary inspection without installed Apple apps."""

from __future__ import annotations

import io
import json
import re
import shlex
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from importlib.util import find_spec
from pathlib import Path
from types import ModuleType
from unittest.mock import patch

from tools.iwork import __main__ as cli
from tools.iwork import (
    archive,
    bundle,
    cells,
    charts,
    dependencies,
    diagnostics,
    examples,
    headers,
    inventory,
    links,
    lists,
    merges,
    owners,
    registry,
    samples,
    schema,
    wire,
)

FIXTURES = schema.ROOT / "test-data/iwork"
HAVE_PROTO = (
    shutil.which("protoc") and find_spec("google") and find_spec("google.protobuf")
)


def uint(n):
    data = bytearray()
    while n > 127:
        data.append(128 | (n & 127))
        n >>= 7
    return bytes(data) + bytes([n])


def field(tag, value):
    if isinstance(value, int):
        return uint(tag << 3) + uint(value)
    return uint((tag << 3) | 2) + uint(len(value)) + value


def ref(identifier):
    return field(1, identifier)


def record(identifier, kind, data, index=0):
    return archive.Record("Document.iwa", identifier, kind, 0, b"", 100, data, index)


def section(header, payload=b""):
    return uint(len(header)) + header + payload


def info(kind, length, extra=b""):
    return field(2, field(1, kind) + field(3, length) + extra)


def frame(payload):
    # The synthetic records used here fit in a single short Snappy literal.
    assert 0 < len(payload) <= 60
    data = uint(len(payload)) + bytes([(len(payload) - 1) << 2]) + payload
    return b"\0" + len(data).to_bytes(3, "little") + data


def packaged(*entries):
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w", zipfile.ZIP_DEFLATED) as writer:
        for name, value in entries:
            writer.writestr(name, value)
    return data.getvalue()


class Envelope(unittest.TestCase):
    def test_an_unrelated_snappy_module_does_not_disable_the_decoder(self):
        with patch.dict(sys.modules, {"snappy": ModuleType("snappy")}):
            self.assertEqual(archive.unpack(frame(b"A"), 1), b"A")

    def test_portable_decoder_handles_literals_and_overlapping_copies(self):
        # Each of the three copy forms repeats the same two-byte pattern.
        copies = bytes.fromhex("04 41 42 01 02 1e 02 00 0f 02 00 00 00")
        # A two-byte literal length followed by a short copy at distance 256.
        prefix = bytes(range(256)) + b"!"
        large = bytes.fromhex("f4 00 01") + prefix + bytes.fromhex("21 00")
        with patch.dict(sys.modules, {"snappy": None}):
            for data, expected in [
                (copies, b"AB" * 9),
                (large, prefix + prefix[1:5]),
                (b"", b""),
            ]:
                raw = uint(len(expected)) + data
                stream = b"\0" + len(raw).to_bytes(3, "little") + raw
                self.assertEqual(archive.unpack(stream, len(expected)), expected)

    def test_portable_decoder_checks_copy_boundaries_and_declared_size(self):
        with patch.dict(sys.modules, {"snappy": None}):
            for data in (
                "01 f4 00",  # truncated length
                "02 04 41",  # truncated literal
                "01 04 41 42",  # literal exceeds declared length
                "02 00 41",  # short output
                "01 02 01",  # missing high byte of copy offset
                "05 00 41 01 00",  # zero offset
                "05 00 41 01 02",  # before start
                "04 00 41 01 01",  # copy exceeds declared length
            ):
                raw = bytes.fromhex(data)
                stream = b"\0" + len(raw).to_bytes(3, "little") + raw
                with self.subTest(data=data), self.assertRaises(ValueError):
                    archive.unpack(stream, 10)

    def test_asset_length_keeps_zero_distinct_from_absence(self):
        payload = field(4, field(1, 3)) + field(4, field(1, 4) + field(18, 0))
        entries = dict(links.asset_entries(record(2, 11006, payload)))
        self.assertIsNone(entries[3]["materialized_length"])
        self.assertEqual(entries[4]["materialized_length"], 0)
        bad = field(4, field(1, 5) + field(18, 0) + field(18, 1))
        with self.assertRaisesRegex(ValueError, "duplicate materialized length"):
            dict(links.asset_entries(record(2, 11006, bad)))

    def test_limits_and_unknown_wires(self):
        maximum = (1 << 64) - 1
        self.assertEqual(wire.varint(b"_" + uint(maximum), 1), (maximum, 11))
        for invalid in (
            b"\0",
            uint(1 << 32),
            b"\x08\x80",
            b"\x08" + uint(maximum + 1),
            b"\x09\x01",
            b"\x12\x02a",
            b"\x0b",
            b"\x1dabc",
        ):
            with self.subTest(data=invalid), self.assertRaises(ValueError):
                list(wire.tokens(invalid))
        with patch.object(wire, "MAX_FIELDS", 1), self.assertRaises(ValueError):
            list(wire.tokens(ref(1) * 2))

    def test_header_offsets_and_difference_base(self):
        header = ref(0) + info(6001, 2) + info(0, 3, field(7, 0))
        header += info(0, 1, field(7, 0) + field(9, b""))
        first = section(header, b"abcdef")
        data = first + section(info(888, 0))
        records = list(archive.records("part", data))
        self.assertEqual([r.identifier for r in records], [0, 0, 0, None])
        self.assertEqual([r.index for r in records], [0, 1, 2, 0])
        self.assertEqual([r.type_id for r in records], [6001, 0, 0, 888])
        self.assertEqual([r.schema_type for r in records], [6001, 6001, 0, 888])
        self.assertEqual([r.payload for r in records], [b"ab", b"cde", b"f", b""])
        for r in records:
            self.assertEqual(data[r.offset : r.offset + len(r.payload)], r.payload)
            self.assertEqual(
                data[r.header_offset : r.header_offset + len(r.header)], r.header
            )

    def test_ambiguous_and_incomplete_headers(self):
        for data in (
            section(ref(1)),
            section(ref(1) + ref(2) + info(1, 0)),
            section(field(2, 2)),
            section(field(2, ref(2))),
            section(info(2, 0, ref(3))),
            section(info(2, 1)),
            section(info(1 << 32, 0)),
            section(info(2, 0, field(7, b""))),
        ):
            with self.subTest(data=data), self.assertRaises(ValueError):
                list(archive.records("part", data))

    def test_application_requires_an_unambiguous_root(self):
        keynote = record(1, 1, field(2, ref(4)))
        numbers = record(1, 1, field(8, b""))
        self.assertEqual(archive.application([keynote]), "keynote")
        self.assertEqual(archive.application([numbers]), "numbers")
        self.assertIsNone(archive.application([record(2, 1, numbers.payload)]))
        with self.assertRaisesRegex(ValueError, "ambiguous"):
            archive.application([numbers, keynote])
        self.assertIsNone(registry.lookup(1, None))
        self.assertEqual(registry.lookup(1, "numbers"), "TN.DocumentArchive")
        self.assertEqual(registry.lookup(1, "keynote"), "KN.DocumentArchive")

    def test_reject_mixed_nested_and_linked_index(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            index = root / "Index"
            index.mkdir()
            (index / "linked.iwa").symlink_to(root / "missing")
            with self.assertRaises(ValueError):
                list(archive.members(root))
            (root / "Index.zip").write_bytes(b"")
            with self.assertRaises(ValueError):
                list(archive.members(root))
            entry = "Index/part.iwa", b""
            inner = "Index.zip", packaged(entry)
            for blob in (
                packaged(entry, inner),
                packaged(("Index.zip", packaged(inner))),
            ):
                with self.assertRaises(ValueError):
                    list(archive.zip_members(io.BytesIO(blob)))

    def test_multi_frame_input_and_size_limit(self):
        plain = section(ref(4) + info(6001, 3), b"abc")
        data = frame(plain[:3]) + frame(plain[3:])
        self.assertEqual(archive.unpack(data, len(plain)), plain)
        for invalid, limit in (
            (data, len(plain) - 1),
            (data[:-1], 200),
            (b"\1" + data[1:], 200),
        ):
            with self.assertRaises(ValueError):
                archive.unpack(invalid, limit)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "part.iwa").write_bytes(data)
            inner = packaged(("Index/part.iwa", data))
            (root / "Index.zip").write_bytes(inner)
            (root / "outer.pages").write_bytes(packaged(("Index.zip", inner)))
            for source in (
                root,
                root / "part.iwa",
                root / "Index.zip",
                root / "outer.pages",
            ):
                with self.subTest(source=source):
                    (item,) = archive.read(source)
                    self.assertEqual(
                        (item.identifier, item.type_id, item.payload), (4, 6001, b"abc")
                    )


class CalculationOwners(unittest.TestCase):
    def test_volatile_ranges_preserve_owners_wire_order_and_absence(self):
        def trace(body):
            return owners.volatile_sets(record(500, 4008, field(6, body)), 6)

        self.assertIsNone(owners.volatile_sets(record(500, 4008, b""), 6))
        self.assertEqual(trace(b""), [])
        # Numbers groups C2:C4, C6 and C8 under column two.
        random = bytes.fromhex(
            "12 14 0a 12 08 02 12 0e 0a 04 08 01 10 03 0a 02 08 05 0a 02 08 07"
        )
        geometry = field(7, field(1, field(1, 12) + field(2, random[2:])))
        first, empty, second = trace(geometry + field(1, b"") + random)
        self.assertEqual((first["kind"], first["offset"]), ("geometry", 102))
        self.assertEqual(
            (empty["kind"], empty["length"], empty["ranges"]), ("time", 0, [])
        )
        self.assertEqual(second["kind"], "random")
        self.assertEqual(second["offset"], 102 + len(geometry) + 2)
        for group, owner in [(first, 12), (second, 6)]:
            self.assertEqual(group["count"], 3)
            self.assertEqual(
                group["ranges"],
                [{"owner": owner, "range": span} for span in ("C2:C4", "C6", "C8")],
            )

    def test_volatile_ranges_do_not_expand_or_accept_invalid_bounds(self):
        def group(rows):
            column = field(1, 0) + field(2, rows)
            return field(2, field(1, column))

        def trace(body):
            return owners.volatile_sets(record(500, 4008, field(6, body)), 0)

        large = field(1, field(1, 0) + field(2, 0x7FFF_FFFF))
        (item,) = trace(group(large))
        self.assertEqual(item["ranges"], [{"owner": 0, "range": "A1:A2147483648"}])
        (many,) = trace(group(b"".join(field(1, field(1, i * 2)) for i in range(40))))
        self.assertEqual((many["count"], len(many["ranges"])), (40, 32))
        self.assertIn("+8 more", owners.describe_volatile([many]))
        for malformed in [
            group(large) * 2,
            group(field(1, 2)),
            group(field(1, field(1, 9) + field(2, 8))),
            group(field(1, field(1, 0xFFFF_FFFF))),
            field(7, field(1, field(2, b""))),
        ]:
            with self.assertRaises(ValueError):
                trace(malformed)

    def test_links_require_both_owner_numbers_and_uuids(self):
        raw = bytes(range(16))
        low, high = struct.unpack("<QQ", raw)
        pair = field(1, low) + field(2, high)
        cf = b"".join(
            field(i, word) for i, word in enumerate(struct.unpack("<4I", raw), 2)
        )
        key = field(1, field(1, 0) + field(2, cf))
        app = record(1, 1, field(8, field(4, ref(2))))
        dependency = record(3, 4008, field(1, pair) + field(2, 0) + field(11, ref(4)))
        table = record(4, 6000, field(2, ref(5)))
        model = record(5, 6001, field(1, raw.hex().encode()))

        direct = field(6, ref(3))

        def status(
            directory=key,
            refs=direct,
            target=dependency,
            drawable=table,
            more=(),
        ):
            tracker = field(3, directory) + refs
            engine = record(2, 4000, field(2, tracker))
            records = [app, engine, target, drawable, model, *more]
            (item,) = owners.table_owners(records, "numbers", 5)
            return item["status"]

        self.assertEqual(status(), "found")
        self.assertEqual(status(key + key), "ambiguous owner map")
        self.assertEqual(status(key + field(2, 0)), "unregistered")
        self.assertEqual(status(key + field(2, b"\x00")), "unregistered")
        self.assertEqual(status(refs=b""), "no dependency record")
        self.assertEqual(status(more=[dependency]), "no dependency record")
        self.assertEqual(
            status(more=[record(9, 6001, model.payload)]), "ambiguous table identity"
        )
        wrong = record(3, 4008, field(1, pair) + field(2, 1))
        self.assertEqual(status(target=wrong), "conflicting dependency")
        self.assertEqual(
            status(drawable=record(4, 6000, field(2, ref(7)))),
            "missing or conflicting drawable",
        )
        with self.assertRaisesRegex(ValueError, "duplicate dependency"):
            status(refs=field(6, ref(3)) * 2)
        self.assertIsNone(owners.uuid_from_words(field(1, raw)))
        self.assertIsNone(owners.uuid_from_words(field(2, 0)))

    def test_owners_across_applications_and_pivot_views(self):
        for name in (
            "pages/floating-table.pages",
            "keynote/slide-table-read-native.key",
            "numbers/volatile-highlight-native.numbers",
        ):
            records = list(archive.read(FIXTURES / name))
            rows = list(owners.table_owners(records, archive.application(records)))
            self.assertEqual(len(rows), 7)
            grid, styles, *others = rows
            self.assertTrue(all(i["status"] == "found" for i in rows))
            self.assertEqual({i["base"] for i in [styles, *others]}, {grid["uuid"]})
        self.assertEqual(
            (grid["owner"], grid["object"], grid["drawable"]), (6, 904993, 904712)
        )
        self.assertEqual(
            (styles["owner"], styles["object"], styles["path"]), (9, 904990, [39])
        )
        pivot = list(
            archive.read(
                FIXTURES / "numbers/pivot-all-summary-functions-native.numbers"
            )
        )
        grids = {
            i["model"]: i
            for i in owners.table_owners(pivot, "numbers")
            if i["role"] == "grid"
        }
        self.assertEqual(grids[906378]["base"], grids[906406]["uuid"])
        self.assertEqual(grids[906378]["status"], "found")
        self.assertNotIn("drawable", grids[906378])
        legacy = list(
            archive.read(FIXTURES / "pages/source-built-hidden-axes-legacy.pages")
        )
        grid, hidden = owners.table_owners(legacy, "pages")
        self.assertEqual((grid["status"], hidden["status"]), ("found", "unmapped"))


class FormulaDependencies(unittest.TestCase):
    @staticmethod
    def source(blocks, *tiles, retired=b""):
        uid = field(1, 1) + field(2, 0)
        cf = field(2, 1) + field(3, 0) + field(4, 0) + field(5, 0)
        directory = field(1, field(1, 0) + field(2, cf)) + retired
        tracker = field(3, directory) + field(6, ref(3))
        return [
            record(1, 1, field(8, field(4, ref(2)))),
            record(2, 4000, field(2, tracker)),
            record(3, 4008, field(1, uid) + field(2, 0) + blocks),
            *tiles,
        ]

    def test_engine_owner_roles_and_base_identity_are_independent(self):
        zero = field(1, 0) + field(2, 0)
        blocks = field(3, 1) + field(12, zero)
        (item,) = owners.engine_owners(self.source(blocks), "numbers")
        self.assertEqual(
            (item["owner"], item["owner_kind"], item["relation"]), (0, 1, "base + kind")
        )
        self.assertNotIn("base_owner", item)
        unknown = field(3, 999) + field(12, zero)
        (item,) = owners.engine_owners(self.source(unknown), "numbers")
        self.assertEqual((item["role"], item["relation"]), ("unknown", "different"))
        maximum = field(1, 2**64 - 1) + field(2, 0)
        overflow = field(3, 1) + field(12, maximum)
        (item,) = owners.engine_owners(self.source(overflow), "numbers")
        self.assertEqual(item["relation"], "overflow")
        retired = self.source(blocks, retired=field(2, 0))
        (item,) = owners.engine_owners(retired, "numbers")
        self.assertEqual(item["status"], "unregistered")
        self.assertNotIn("role", item)

    def test_engine_owners_include_chart_and_pivot_bases(self):
        def rows(name):
            output = io.StringIO()
            source = str(FIXTURES / "numbers" / name)
            with redirect_stdout(output):
                self.assertEqual(cli.main(["owners", source, "--engine", "--json"]), 0)
            return {
                row["owner"]: row
                for row in map(json.loads, output.getvalue().splitlines())
            }

        chart = rows("chart-data-native.numbers")
        self.assertEqual(
            (chart[22]["role"], chart[22]["drawable_type"]), ("chart", 5021)
        )
        self.assertEqual((chart[11]["base_owner"], chart[11]["owner_kind"]), (6, 5))
        self.assertEqual(
            (chart[7]["role"], chart[8]["role"]), ("hidden rows", "hidden columns")
        )
        self.assertNotIn("base_owner", chart[15])
        self.assertEqual(chart[15]["relation"], "base + kind")
        pivot = rows("pivot-all-summary-functions-native.numbers")
        self.assertEqual(pivot[27]["base_owner"], 37)
        for key, kind in [(102, 205), (103, 206)]:
            self.assertEqual(
                (pivot[key]["owner_kind"], pivot[key]["base_owner"]), (kind, 27)
            )
            self.assertEqual(pivot[key]["relation"], "base + kind")

    def test_pairs_packed_and_interleaved_edges_without_losing_multiplicity(self):
        host = field(1, 2) + field(2, 0)
        unpacked = field(2, 1) + field(1, 128) + field(1, 0) + field(2, 2)
        packed = field(1, uint(0) + uint(128)) + field(2, 2) + field(2, 1)
        inline = field(4, field(1, host + field(6, unpacked)))
        tile = field(1, 0) + field(2, 0) + field(3, 0)

        def compare(edges, flags=b""):
            body = tile + field(4, host + flags + field(6, edges))
            records = self.source(
                inline + field(13, field(1, ref(5))), record(5, 4009, body)
            )
            return list(dependencies.dependencies(records, "numbers", 0, "c1"))

        a, b = compare(packed)
        self.assertEqual((a["copies"], b["copies"]), ("match", "match"))
        self.assertEqual(
            a["inputs"], [{"owner": 0, "cell": cell} for cell in ("B129", "C1")]
        )
        self.assertEqual(b["inputs"], a["inputs"][::-1])
        for edges, flags in [
            (packed + field(1, 0) + field(2, 2), b""),
            (packed, field(5, 1)),
            (packed, field(4, 1)),
            (packed, field(3, 1)),
        ]:
            self.assertEqual(
                {item["copies"] for item in compare(edges, flags)}, {"conflict"}
            )
        with patch.object(dependencies, "MAX_FIELDS", 2), self.assertRaises(ValueError):
            compare(packed)

    def test_rejects_incomplete_or_ambiguous_dependencies(self):
        host = field(1, 1) + field(2, 2)
        link = field(13, field(1, ref(5)))
        tile = record(5, 4009, field(1, 0) + field(2, 0) + field(3, 0))
        for records in [
            self.source(link),
            self.source(link, record(5, 4010, field(1, 0))),
            self.source(link, record(5, 4009, field(1, 1))),
            self.source(link, tile, tile),
            self.source(link, tile, retired=field(2, 0)),
            self.source(field(13, field(1, ref(5)) * 2), tile),
            self.source(field(5, field(2, host))),
            self.source(field(5, field(2, host + field(3, b"") + field(4, b"")))),
            self.source(link)[:-1],
        ]:
            with self.assertRaises(ValueError):
                list(dependencies.dependencies(records, "numbers"))
        for edges in [
            field(1, 1),
            field(3, 1) + field(4, 1),
            field(3, 1) + field(4, 1) + field(5, 9),
            field(1, 1 << 32) + field(2, 2),
            field(1, b"\x80") + field(2, 2),
        ]:
            records = self.source(field(4, field(1, host + field(6, edges))))
            with self.assertRaises(ValueError):
                list(dependencies.dependencies(records, "numbers"))

    def test_rectangles_use_default_sizes_and_inclusive_bounds(self):
        inline = field(1, 3) + field(2, 2)
        rect = field(1, 0) + field(2, 1) + field(3, 0) + field(4, 0xFFFFFFFF)
        ref_body = field(1, 0) + field(2, rect)
        block = field(5, field(2, inline + field(4, ref_body)))
        host = field(2, 2) + field(3, 3)
        start = field(2, 0) + field(3, 1)

        def compare(size, coord=host):
            target = field(1, start) + field(2, size)
            body = field(1, 0) + field(2, field(1, coord) + field(2, target))
            links = block + field(15, field(1, ref(5)))
            return list(
                dependencies.dependencies(
                    self.source(links, record(5, 4010, body)), "numbers"
                )
            )

        a, b = compare(field(2, 0xFFFFFFFF))
        self.assertEqual((a["copies"], b["host"]), ("match", "C4"))
        self.assertEqual(b["inputs"], [{"owner": 0, "range": "A2:A4294967296"}])
        self.assertEqual(compare(b"")[1]["inputs"][0]["range"], "A2:A2")
        for invalid in (field(2, 0), field(1, 0), field(2, 1 << 32)):
            with self.assertRaises(ValueError):
                compare(invalid)
        with self.assertRaises(ValueError):
            compare(b"", b"\x0d\0\0\0\0")

    def test_chart_and_grid_precedents_with_physical_offsets(self):
        def inspect(name, owner, host):
            source = FIXTURES / "numbers" / (name + ".numbers")
            out = io.StringIO()
            with (
                patch.object(schema.Schema, "load", side_effect=AssertionError),
                redirect_stdout(out),
            ):
                self.assertEqual(
                    cli.main(
                        [
                            "dependencies",
                            str(source),
                            "--owner",
                            str(owner),
                            "--host",
                            host,
                            "--json",
                        ]
                    ),
                    0,
                )
            return [json.loads(line) for line in out.getvalue().splitlines()]

        inline, tile = inspect("chart-data-native", 22, "c1")
        for item in (inline, tile):
            self.assertEqual(
                (item["drawable"], item["drawable_type"], item["owner_kind"]),
                (905656, 5021, 2),
            )
            self.assertEqual(item["inputs"], [{"owner": 6, "cell": "A2"}])
            self.assertEqual(item["copies"], "match")
        self.assertEqual(
            [(row["object"], row["offset"], row["length"]) for row in (inline, tile)],
            [(905663, 3495, 14), (905689, 4103, 14)],
        )
        cells = inspect("text-formula-with-number", 6, "H2")
        self.assertEqual([item["type"] for item in cells], [4008, 4009, 4008, 4010])
        for item in cells:
            self.assertEqual(item["copies"], "match")
            self.assertEqual(
                item["inputs"],
                [] if item["kind"] == "cell" else [{"owner": 6, "range": "B2:B6"}],
            )
        (single,) = inspect("pivot-all-summary-functions-native", 48, "AB3")
        self.assertEqual(single["copies"], "tile only")
        self.assertEqual(single["inputs"], [{"owner": 103, "cell": "J1"}])


class MergeFormulas(unittest.TestCase):
    def test_model_formula_positions_and_host_ranges_in_all_three_apps(self):
        for name, grid, owner, span, link_status in [
            ("numbers/table-merges-native.numbers", 2, 7, "B11:C12", "match"),
            ("pages/body-table-merges-native.pages", 2, 7, "C4:D4", "match"),
            ("keynote/slide-table-merges-native.key", 4, 9, "B4:C5", "match"),
            ("keynote/slide-table-read-native.key", 4, 9, "B4:C5", "absent"),
        ]:
            records = list(archive.read(FIXTURES / name))
            tables = list(merges.merges(records, archive.application(records)))
            self.assertFalse(any(item["issues"] for item in tables))
            (item,) = [t for t in tables if t["formulas"]]
            self.assertEqual((item["grid"], item["owner"]), (grid, owner))
            self.assertEqual(item["uuid_links"], link_status)
            self.assertEqual(item["next_index"], 1)
            (entry,) = item["formulas"]
            self.assertEqual((entry["host"], entry["range"]), ("A1", span))
            self.assertIn(span, merges.describe_merges(item))
            model = archive.object_index(records)[item["model"]]
            start = entry["offset"] - model.offset
            (pair,) = wire.tokens(model.payload[start : start + entry["length"]])
            self.assertEqual(pair.tag, 3)
            self.assertEqual(cells.singular(pair.value, {1: 0})[1].value, 0)

    @staticmethod
    def numbers():
        return list(archive.read(FIXTURES / "numbers/table-merges-native.numbers"))

    @staticmethod
    def change(data, tag, rewrite):
        (node,) = (t for t in wire.tokens(data) if t.tag == tag)
        return data[: node.start] + rewrite(node.value) + data[node.end :]

    def test_missing_or_disagreeing_calculation_copies(self):
        for target, tag in [
            (905088, 7),
            (905097, 14),
            (905097, 4),
            (905097, 5),
            (914556, 4),
            (914557, 2),
        ]:
            records = self.numbers()
            obj = archive.object_index(records)[target]
            obj.payload = self.change(obj.payload, tag, lambda _: b"")
            (result,) = merges.merges(records, "numbers")
            self.assertTrue(result["issues"], (target, tag))
            if tag in (7, 14):
                self.assertEqual(result["uuid_links"], "conflict")
        # Point just the range tile at a different live owner.
        records = self.numbers()
        tile = archive.object_index(records)[914557]
        tile.payload = self.change(tile.payload, 1, lambda _: field(1, 7))
        (item,) = merges.merges(records, "numbers")
        self.assertTrue(any("conflicting" in issue for issue in item["issues"]))
        with (
            patch.object(cli, "read", return_value=records),
            redirect_stderr(io.StringIO()),
            redirect_stdout(io.StringIO()),
        ):
            self.assertEqual(cli.main(["merges", "sample", "--check"]), 1)
            self.assertEqual(cli.main(["merges", "sample", "--json"]), 0)
            self.assertEqual(cli.main(["merges", "sample", "--model", "0"]), 1)

    def test_cursor_survives_last_unmerge_and_duplicate_indices_are_invalid(self):
        def replace_store(transform):
            records = self.numbers()
            model = archive.object_index(records)[905051]
            model.payload = self.change(
                model.payload,
                47,
                lambda owner: field(
                    47, self.change(owner, 2, lambda store: field(2, transform(store)))
                ),
            )
            return list(merges.merges(records, "numbers"))

        (empty,) = replace_store(lambda _: field(2, 1))
        self.assertEqual((empty["next_index"], empty["formulas"]), (1, []))
        self.assertIn("without a merge formula", " ".join(empty["issues"]))
        with self.assertRaisesRegex(ValueError, "merge index"):
            replace_store(lambda store: self.change(store, 2, lambda _: field(2, 0)))
        with self.assertRaisesRegex(ValueError, "merge index"):
            replace_store(
                lambda store: self.change(store, 3, lambda entry: field(3, entry) * 2)
            )
        with self.assertRaisesRegex(ValueError, "outside"):
            merges._axis(field(1, 3) + field(2, 2), 4)
        with self.assertRaisesRegex(ValueError, "outside"):
            merges._axis(field(1, 2), 2)


class HeaderNames(unittest.TestCase):
    def test_axis_requires_inverse_maps_in_either_encoding(self):
        first = field(1, 10) + field(2, 1)
        second = field(1, 20) + field(2, 1)
        ids = field(1, first) + field(1, second)
        columns = field(2, b"\x01\x00") + field(3, 1) + field(3, 0)
        self.assertEqual(
            headers._axis(ids + columns, 1, 2),
            {
                diagnostics.uuid_from_pair(first): 1,
                diagnostics.uuid_from_pair(second): 0,
            },
        )
        for body in [
            ids + field(2, b"\x01\x00") + field(3, b"\x00\x01"),
            ids + field(2, b"\x00\x00") + field(3, b"\x00\x01"),
            ids + field(2, b"\x02\x01") + field(3, b"\x00\x01"),
            field(1, first) * 2 + columns,
            ids + field(2, b"\x01\x80"),
            ids,
        ]:
            with self.assertRaises(ValueError):
                headers._axis(body, 1, 2)
        with patch.object(headers, "MAX_FIELDS", 1), self.assertRaises(ValueError):
            headers._axis(ids + columns, 1, 2)

    def test_preserves_presence_and_rejects_ambiguous_tiles(self):
        root = record(1, 1, field(8, field(4, ref(2))))
        engine = record(2, 4000, field(14, ref(3)))
        manager = record(3, 6366, field(4, ref(4)))
        precedent = field(2, b"\x0d\x01\x00\x02\x00")
        entry = field(1, b"one") + precedent
        empty = field(1, b"two") + precedent + field(3, b"")
        tile = record(4, 6365, field(3, entry) + field(3, empty))
        records = [root, engine, manager, tile]
        first, second = headers.header_names(records, "numbers")
        self.assertEqual(first["precedent"], {"packed": 0x20001})
        self.assertEqual(first["offset"], 100)
        self.assertIsNone(first["uses"])
        self.assertEqual(second["uses"], [])
        for broken in [
            records[1:],
            records[:-1],
            records + [tile],
            [root, engine, record(3, 6366, manager.payload * 2), tile],
            [root, engine, manager, record(4, 6001, tile.payload)],
        ]:
            with self.assertRaises(ValueError):
                list(headers.header_names(broken, "numbers"))

    def test_retired_and_non_header_uses_keep_their_identities(self):
        def uid(i):
            return field(1, i) + field(2, 0)

        owner, col, row = uid(1), uid(2), uid(3)
        uuid = diagnostics.uuid_from_pair(owner)
        model = record(
            5,
            6001,
            field(1, uuid.hex.encode())
            + field(6, 1)
            + field(7, 1)
            + field(9, 1)
            + field(46, ref(6)),
        )
        axes = record(
            6,
            6267,
            field(1, col)
            + field(2, 0)
            + field(3, 0)
            + field(4, row)
            + field(5, 0)
            + field(6, 0),
        )
        column = field(1, col) + field(2, row)
        use = field(1, field(1, owner) + field(2, field(1, column)))

        def resolve(extra, more=()):
            manager = record(3, 6366, field(3, field(1, owner) + extra))
            objects = archive.object_index([model, axes, *more])
            tables = headers._tables(manager, objects)
            (item,) = headers._uses(use, tables)
            return item

        header = field(5, row)
        found = resolve(header)
        self.assertEqual(found["cell"], "A1")
        self.assertEqual(resolve(b"")["status"], "outside current headers")
        for item in [
            resolve(header + field(3, 1)),
            resolve(header, [record(7, 6001, model.payload)]),
        ]:
            self.assertNotIn("cell", item)
            self.assertEqual(item["table_uuid"], str(uuid))
            self.assertEqual(item["row_uuid"], found["row_uuid"])
            self.assertEqual(item["column_uuid"], found["column_uuid"])
        with patch.object(headers, "MAX_FIELDS", 1), self.assertRaises(ValueError):
            headers._uses(use * 2, {})

    def test_native_headers_resolve_shared_names_and_keep_pivot_ids(self):
        def names(path):
            records = list(archive.read(FIXTURES / "numbers" / path))
            return {t["fragment"]: t for t in headers.header_names(records, "numbers")}

        mixed = names("mixed-controls.numbers")
        self.assertEqual(mixed["0"]["uses"], [])
        self.assertEqual([s["cell"] for s in mixed["2"]["uses"]], ["F1", "C1"])
        self.assertEqual(mixed["choice"]["uses"][0]["cell"], "F1")
        pivot = names("pivot-all-summary-functions-native.numbers")
        for key in ("columns", "rows"):
            (site,) = pivot[key]["uses"]
            self.assertEqual(site["status"], "missing axis identity")
            self.assertEqual(site["model"], 906406)
            self.assertNotIn("cell", site)

    def test_cli_month_name_uses_the_table_map_without_protoc(self):
        out = io.StringIO()
        source = str(FIXTURES / "numbers/chart-arrangement-native.numbers")
        with (
            patch.object(schema.Schema, "load", side_effect=AssertionError),
            redirect_stdout(out),
        ):
            self.assertEqual(
                cli.main(["headers", source, "--find", "ApR", "--json"]), 0
            )
        item = json.loads(out.getvalue())
        self.assertEqual(item["fragment"], "april")
        self.assertEqual(item["precedent"], {"column": 3, "row": 1})
        self.assertEqual(item["uses"][0]["cell"], "B1")


class ChartFonts(unittest.TestCase):
    @staticmethod
    def paragraph(identifier, properties, parent=b""):
        return record(identifier, 2022, field(1, parent) + field(11, properties))

    @staticmethod
    def chart(data=b""):
        return record(50, 5021, field(10000, data + field(20, ref(70))))

    def test_source_offsets_and_indices_in_three_native_documents(self):
        for path, identifier, count, unique, title in [
            ("numbers/chart-arrangement-native.numbers", 905656, 30, 30, 12),
            ("pages/chart-arrangement-native.pages", 1732728, 30, 29, 12),
            ("keynote/chart-titles-native-resaved.key", 2652672, 25, 25, 50),
        ]:
            records = list(archive.read(FIXTURES / path))
            objects = archive.object_index(records)
            rows = list(charts.chart_fonts(records, identifier))
            self.assertEqual([x["slot"] for x in rows], list(range(count)))
            self.assertEqual(len({x["style"] for x in rows}), unique)
            self.assertEqual(rows[13]["size_pt"], title)
            self.assertIn("title", [x["property"] for x in rows[13]["roles"]])
            for row in rows:
                chart = objects[identifier]
                self.assertEqual(row["reference_member"], chart.member)
                pos = row["reference_offset"] - chart.offset
                self.assertEqual(wire.varint(chart.payload, pos)[0], row["style"])
                for role in row["roles"]:
                    source = objects[role["source"]]
                    self.assertEqual(role["index_member"], source.member)
                    pos = role["index_offset"] - source.offset
                    self.assertEqual(wire.varint(source.payload, pos)[0], row["slot"])
                supplier = objects[row["sources"]["size_pt"]]
                self.assertEqual(row["size_member"], supplier.member)
                start = row["size_offset"] - supplier.offset
                self.assertEqual(
                    supplier.payload[start - 1 : start + 4],
                    b"\x1d" + struct.pack("<f", row["size_pt"]),
                )

    def test_repeated_slots_and_mixed_sizes_without_schema_compiler(self):
        source = str(FIXTURES / "numbers/chart-font-size-two-sheet.numbers")
        out = io.StringIO()
        with (
            patch.object(schema.Schema, "load", side_effect=AssertionError),
            redirect_stdout(out),
        ):
            self.assertEqual(
                cli.main(["chart-fonts", source, "--chart", "50", "--json"]), 0
            )
        rows = list(map(json.loads, out.getvalue().splitlines()))
        self.assertEqual(len(rows), 30)
        self.assertEqual({(r["style"], r["size_pt"]) for r in rows}, {(92, 13)})
        self.assertNotIn("bold", rows[0])
        records = list(
            archive.read(FIXTURES / "numbers/chart-arrangement-native.numbers")
        )
        rows = list(charts.chart_fonts(records))
        self.assertEqual(
            sorted(r["size_pt"] for r in rows), [10] * 10 + [12] * 17 + [30] * 2 + [32]
        )
        self.assertEqual((rows[13]["style"], rows[13]["size_offset"]), (904226, 28755))
        self.assertIs(rows[13]["bold"], False)
        self.assertIn("chart[0].title", charts.describe_font(rows[13]))

    def test_parent_fields_explicit_defaults_and_sparse_series(self):
        private = field(1, 3) + field(2, field(1, 2) + field(2, ref(40)))
        style = record(40, 5028, field(1, field(3, ref(41))))
        parent = record(41, 5028, field(10000, field(19, 0)))
        base = self.paragraph(
            71, field(5, b"Family") + field(1, 1) + b"\x1d" + struct.pack("<f", 12.5)
        )
        leaf = self.paragraph(70, field(4, 1) + field(1, 0), field(3, ref(71)))
        (row,) = charts.chart_fonts(
            [self.chart(field(18, private)), style, parent, base, leaf]
        )
        self.assertEqual(row["sources"], {"name": 70, "bold": 70, "size_pt": 71})
        self.assertIsNone(row["name"])
        self.assertIs(row["bold"], False)
        self.assertEqual(row["size_pt"], 12.5)
        self.assertNotIn("italic", row)
        (role,) = row["roles"]
        self.assertEqual(
            (role["group"], role["position"], role["property"]),
            ("private_series", 2, "bar_label"),
        )
        self.assertEqual((role["style"], role["source"]), (40, 41))

    def test_absent_or_conflicting_properties(self):
        (row,) = charts.chart_fonts([self.chart(), self.paragraph(70, b"")])
        self.assertEqual(row["sources"], {})
        self.assertNotIn("size_pt", row)
        self.assertIn("size absent", charts.describe_font(row))
        for invalid in [
            field(3, 1),
            field(1, 2),
            field(2, 0) * 2,
            field(4, 1) + field(5, b"Name"),
            field(4, 0),
            field(5, b"\xff"),
            *[
                b"\x1d" + struct.pack("<f", size)
                for size in [float("nan"), float("inf"), -1, 0]
            ],
        ]:
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                list(charts.chart_fonts([self.chart(), self.paragraph(70, invalid)]))

    def test_unresolved_styles_indices_and_amplification(self):
        valid = self.paragraph(70, b"")
        entry = field(2, field(1, 1) + field(2, ref(40)))
        for records in [
            [self.chart()],
            [self.chart(), valid, valid],
            [self.chart(), record(70, 5022, b"")],
            [self.chart(), self.paragraph(70, b"", field(3, ref(70)))],
            [
                self.chart(field(9, ref(40))),
                record(40, 5022, field(10000, field(20, 1))),
                valid,
            ],
            [self.chart(field(18, field(1, 1) + entry)), record(40, 5028, b""), valid],
            [
                self.chart(field(18, field(1, 2) + entry * 2)),
                record(40, 5028, b""),
                valid,
            ],
        ]:
            with self.subTest(records=records), self.assertRaises(ValueError):
                list(charts.chart_fonts(records))
        repeated = self.chart(field(20, ref(70)))
        with (
            patch.object(charts, "MAX_FIELDS", 1),
            self.assertRaisesRegex(ValueError, "too many"),
        ):
            list(charts.chart_fonts([repeated, valid]))
        with (
            patch.object(charts, "MAX_BYTES", len(repeated.member) * 2 + 3),
            self.assertRaisesRegex(ValueError, "too much"),
        ):
            list(charts.chart_fonts([repeated, self.paragraph(70, field(5, b"AB"))]))


class PackedCells(unittest.TestCase):
    def test_decode_worked_tile_cell_without_schema_compiler(self):
        page = (schema.GUIDE / "cells.md").read_text(encoding="utf-8")
        data = " ".join(re.findall(r"^\+\d+  ([\da-f ]+)$", page, re.MULTILINE))
        out = io.StringIO()
        with (
            patch.object(schema.Schema, "load", side_effect=AssertionError),
            redirect_stdout(out),
        ):
            self.assertEqual(cli.main(["decode", "tile-cell", data, "--json"]), 0)
        row = json.loads(out.getvalue())
        self.assertEqual(row["flags"], "0x00083201")
        self.assertEqual(
            [(v["offset"], v["value"]) for v in row["slots"]],
            [(12, "13.5"), (28, 1), (32, 1), (36, 2), (40, 2)],
        )

    def test_decimal_fidelity_and_truncation(self):
        coefficient = 10**34 - 1
        decimal = ((1 << 127) | (6175 << 113) | coefficient).to_bytes(16, "little")
        data = struct.pack("<BB4xHI", 5, 2, 4, 1 | 32) + decimal + struct.pack("<I", 7)
        result = cells.unpack_cell(data)
        self.assertEqual(result["explicit"], "0x0004")
        number, style = result["slots"]
        self.assertEqual(number["value"], "-" + "9" * 33 + ".9")
        self.assertEqual((style["offset"], style["value"]), (28, 7))
        self.assertIn("outside finite", cells.decimal_value(b"\xff" * 16))
        self.assertIn("opaque", cells.unpack_cell(b"\6unknown"))
        for end in (0, 4, 12, 27, 31):
            with self.assertRaises(ValueError):
                cells.unpack_cell(data[:end])

    def test_transposed_formula_warning_is_a_separate_word(self):
        data = bytes.fromhex(
            "050200000000000001321000 05000000000000000000000000004030"
            "06000000 01000000 02000000 01000000"
        )
        slots = cells.unpack_cell(data)["slots"]
        self.assertEqual([s["value"] for s in slots], ["5", 6, 1, 2, 1])
        self.assertEqual(
            slots[-1],
            {
                "bit": 20,
                "name": "import_warning_word",
                "offset": 40,
                "value": 1,
                "raw": "01000000",
            },
        )
        with self.assertRaises(ValueError):
            cells.unpack_cell(data[:-1])

    def test_legacy_physical_slot_order(self):
        data = struct.pack("<BB2xI4xII", 4, 3, (1 << 4) | (1 << 9), 7, 8)
        first, second = cells.unpack_cell(data)["slots"]
        self.assertEqual((first["name"], first["value"]), ("rich_text_id", 7))
        self.assertEqual((second["name"], second["value"]), ("string_id", 8))

    def test_sparse_wide_marker_and_absolute_addresses(self):
        blank = bytes([5]) + bytes(11)
        marker = bytes.fromhex("f09fa4a0")
        offsets = struct.pack("<HH", 0, 0xFFFF) + b"\xff\xff" * 254 + b"\3\0"
        row = field(1, 2) + field(2, 2) + field(3, marker) + field(4, marker)
        row += field(6, blank * 2) + field(7, offsets) + field(8, 1)
        tile = record(7, 6002, field(5, row))
        store = field(3, field(1, field(1, 4) + field(2, ref(7))) + field(2, 256))
        tree = field(9, field(1, field(1, 512) + field(2, 4)))
        summary = record(8, 6316, field(2, store + tree))
        owners = cells.tile_map([summary])
        a, b = cells.cells(tile, owners, "both")
        self.assertEqual(
            (a["model_type"], a["cell"], b["cell"]), (6316, "A515", "IW515")
        )
        self.assertTrue(b["legacy_marker"])
        self.assertEqual(b["offset"] - a["offset"], 12)
        self.assertEqual(a["offset"], tile.offset + tile.payload.index(blank * 2))
        plain = record(10, 6001, field(4, store))
        self.assertEqual(cells.tile_map([plain])[7], (10, 1024, 6001))
        for maps in ({}, cells.tile_map([plain, summary])):
            self.assertIsNone(next(cells.cells(tile, maps))["cell"])

    def test_reject_bad_offsets_counts_and_width_flags(self):
        for data in (b"\1", b"\1\0", b"\0\0\0\0", b"\xff\xff", b"\0\0\x03\0"):
            with self.assertRaises(ValueError):
                list(cells.spans(bytes(12), data, True))
        root = field(1, 0) + field(2, 1)
        for body in (
            field(6, b""),
            field(7, b""),
            field(8, 2),
            field(6, b"") + field(7, b""),
        ):
            with self.assertRaises(ValueError):
                list(cells.cells(record(7, 6002, field(5, root + body)), {}))

    def test_list_segments_and_ambiguous_owners(self):
        model = record(1, 6001, field(4, field(4, ref(8))))
        owner = record(8, 6005, field(1, 1) + field(4, ref(9)))
        item = field(3, field(1, 7) + field(2, 1) + field(3, b"one"))
        prefix = field(1, 1) + field(2, field(1, 7) + field(2, 1))
        segment = record(9, 6201, prefix + item)
        slot = {"name": "string_id", "value": 7}

        def resolve(*entries):
            return lists.DataLists([model, owner, *entries], None).resolve(1, slot)

        self.assertEqual(resolve()["status"], "missing or ambiguous segment")
        self.assertEqual(resolve(segment)["text"], "one")
        self.assertEqual(resolve(segment)["entry_owner"], 9)
        self.assertEqual(
            resolve(segment, model)["status"], "missing or ambiguous owner"
        )
        self.assertEqual(resolve(segment, owner)["status"], "missing or ambiguous list")
        segment.payload += item
        self.assertEqual(resolve(segment)["status"], "ambiguous key")
        segment.payload = prefix + field(3, field(1, 8))
        self.assertEqual(resolve(segment)["status"], "key outside segment")

    def test_rejected_formulas_have_a_direct_text_link_or_inline_message(self):
        model = record(1, 6001, field(4, field(12, ref(8))))
        body = record(5, 2001, field(3, b"SUM(") + field(3, b"B2:Other::B2)"))

        def resolve(payload, *objects):
            entry = field(3, field(1, 7) + field(2, 1) + payload)
            owner = record(8, 6005, field(1, 5) + entry)
            catalog = lists.DataLists([model, owner, *objects], None)
            return catalog.resolve(1, {"name": "error_id", "value": 7})

        link = field(4, ref(5))
        inline = field(3, b"inline")
        self.assertEqual(resolve(inline)["text"], "inline")
        self.assertEqual(resolve(link, body)["text"], "SUM(B2:Other::B2)")
        for result in (
            resolve(link),
            resolve(inline + link, body),
            resolve(link, body, body),
            resolve(link, record(5, 6218, field(1, ref(6)))),
            resolve(field(4, ref(5) + field(3, 1)), body),
        ):
            self.assertNotEqual(result["status"], "found")
            self.assertNotIn("text", result)

    def test_native_formula_error_keeps_the_rejected_text_without_an_equals_sign(self):
        path = FIXTURES / "numbers" / "cross-table-errors.numbers"
        records = list(archive.read(path))
        catalog = lists.DataLists(records, None)
        for key, row in ((1, 2), (2, 3)):
            result = catalog.resolve(904538, {"name": "error_id", "value": key})
            self.assertEqual(result["list"], 904484)
            self.assertEqual(result["entry_tag"], 4)
            self.assertEqual(result["target_type"], 2001)
            self.assertEqual(result["text"], f"SUM(B{row}:Other::B{row})")

    def test_rich_text_ranges_count_utf16_code_units(self):
        model = record(1, 6001, field(4, field(17, ref(8))))
        entry = field(3, field(1, 7) + field(2, 1) + field(9, ref(6)))
        owner = record(8, 6005, field(1, 8) + entry)
        rich = record(6, 6218, field(1, ref(5)) + field(2, field(1, 2) + field(2, 2)))
        body = record(5, 2001, field(3, "🌱".encode()) + field(3, "e\u0301x".encode()))
        catalog = lists.DataLists([model, owner, rich, body], None)
        result = catalog.resolve(1, {"name": "rich_text_id", "value": 7})
        self.assertEqual(result["text"], "e\u0301")

    def test_only_rooted_table_errors_propagate_a_cause(self):
        app = record(1, 1, field(8, field(4, ref(2))))
        engine = record(2, 4000, field(2, field(6, ref(3)) + field(6, ref(4))))
        where = field(1, field(2, 1) + field(3, 6))
        origin = field(3, field(1, field(2, 3) + field(3, 11)) + field(2, 6))
        simple = field(1, where + field(2, 2) + origin)
        enhanced = field(2, where + field(2, field(1, 13)) + origin)
        warning = field(2, where + origin + field(4, field(1, 107)))
        problem = (
            field(2, 6) + field(10, enhanced + warning + simple * 2) + field(11, ref(5))
        )
        table = record(3, 4008, field(1, field(1, 1) + field(2, 2)) + problem)
        extra = record(4, 4008, field(1, field(1, 2) + field(2, 1)) + problem)
        drawable = record(5, 6000, field(2, ref(6)))
        model = record(6, 6001, field(1, b"01000000-0000-0000-0200-000000000000"))
        objects = {
            r.identifier: r for r in (app, engine, table, extra, drawable, model)
        }
        result = diagnostics.table_diagnostics(objects, "numbers")
        self.assertEqual(list(result), [(6, "B7")])
        error, warn, one, two = result[6, "B7"]
        self.assertEqual(error["error"], 13)
        self.assertEqual(warn["warnings"], [107])
        self.assertNotIn("cause", warn)
        for item in (error, one, two):
            self.assertEqual(item["cause"], {"owner": 6, "cell": "D12"})
            self.assertEqual(item["object"], 3)
        self.assertEqual(two["offset"] - one["offset"], len(simple))
        del objects[1]
        self.assertFalse(diagnostics.table_diagnostics(objects, "numbers"))


@unittest.skipUnless(HAVE_PROTO, "install protoc and protobuf for schema lookup")
class Reference(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.descriptors = schema.compile_descriptors()
        with patch.object(schema, "compile_descriptors", return_value=cls.descriptors):
            cls.catalog = schema.Schema.load()

    def invoke(self, *args, expected=0):
        output = io.StringIO()
        error = io.StringIO()
        with (
            patch.object(schema.Schema, "load", return_value=self.catalog),
            redirect_stdout(output),
            redirect_stderr(error),
        ):
            status = cli.main(list(map(str, args)))
        self.assertEqual(status, expected, error.getvalue())
        return error.getvalue() if expected else output.getvalue()

    def rows(self, *args):
        return [json.loads(line) for line in self.invoke(*args, "--json").splitlines()]

    @unittest.skipUnless(
        find_spec("markdown"), "install Markdown to generate the reference"
    )
    def test_portable_inspector_reads_real_cells_and_restores_the_catalog(self):
        with tempfile.TemporaryDirectory() as directory:
            tool = Path(directory) / "iwork.pyz"
            with patch.object(schema.Schema, "load", return_value=self.catalog):
                self.assertEqual(bundle.main([str(tool)]), 0)
                before = tool.read_bytes()
                with redirect_stderr(io.StringIO()):
                    self.assertEqual(bundle.main([str(tool)]), 1)
                self.assertEqual(tool.read_bytes(), before)
            with zipfile.ZipFile(tool) as app:
                content = json.loads(app.read("tools/iwork/catalog.json"))
                self.assertFalse(content["examples"])
                self.assertFalse(any("test-data" in name for name in app.namelist()))
            restored = schema.Schema.from_catalog(content)
            self.assertEqual(restored.functions, self.catalog.functions)
            self.assertEqual(restored.enums, self.catalog.enums)
            self.assertEqual(restored.messages, self.catalog.messages)

            def invoke(*args):
                return subprocess.check_output(
                    [sys.executable, "-IS", tool, *args], cwd=directory, text=True
                )

            self.assertEqual(
                invoke("schema", "1", "--app", "keynote"),
                self.invoke("schema", "1", "--app", "keynote"),
            )
            result = invoke(
                "cells",
                FIXTURES / "numbers/value-after-text.numbers",
                "--cell",
                "A1",
                "--resolve",
            )
            self.assertIn("decimal@+12=42.5", result)
            self.assertIn("text_format_id@+36=1 [secondary]", result)
            fonts = invoke(
                "chart-fonts", FIXTURES / "numbers/chart-arrangement-native.numbers"
            )
            self.assertIn("905656[13] → 904226 12.0 pt from 904226 @28755", fonts)
            page = Path(directory) / "reference.html"
            invoke("html", page)
            self.assertEqual(page.read_text(encoding="utf-8"), self.catalog.html())

    def test_native_fields_have_examples_in_the_saved_objects(self):
        actual = examples.native_examples(self.catalog)
        wanted = {
            f"{name}#{tag}"
            for name, message in self.catalog.messages.items()
            for tag, field in message.fields.items()
            if field.basis == "Native"
        }
        self.assertEqual(set(actual), wanted)
        self.assertIn(
            "numbers/chart-font-size-two-sheet.numbers", examples.SOURCE_BUILT
        )
        self.assertFalse(
            any(
                sample["source"].removeprefix("test-data/iwork/")
                in examples.SOURCE_BUILT
                for sample in actual.values()
            )
        )
        offsets = actual["TST.TileRowInfo#8"]["observations"]
        self.assertGreater(offsets["numbers"]["true"], 0)
        self.assertGreater(offsets["pages"]["false"], 0)
        for address, sample in actual.items():
            if sample["wire"] == 2:
                continue
            owner, tag = address.rsplit("#", 1)
            raw = bytes.fromhex(sample["hex"])
            (decoded,) = wire.leaves(self.catalog, owner, raw, 0)
            self.assertIn(f"#{tag}[0]", decoded.path)
            self.assertEqual(decoded.size, sample["size"])
            self.assertEqual(decoded.value, sample["value"])
        for address in (
            "KN.TransitionAttributesArchive#9",
            "TST.TileRowInfo#8",
            "TSWP.StorageArchive#16",
            "TSP.MessageInfo#1",
        ):
            sample = actual[address]
            command = shlex.split(sample["command"])
            self.assertEqual(command[:3], ["python3", "-m", "tools.iwork"])
            command[4] = schema.ROOT / command[4]
            leaves = self.rows(*command[3:])
            self.assertTrue(
                any(
                    item["member"] == sample["member"]
                    and item["object"] == sample["object"]
                    and item["message_index"] == sample["message_index"]
                    and sample["offset"] <= item["offset"]
                    and item["offset"] + item["size"]
                    <= sample["offset"] + sample["size"]
                    for item in leaves
                ),
                address,
            )
        twist = actual["KN.TransitionAttributesArchive#9"]
        self.assertEqual(twist["hex"], "4d 33 33 53 40")
        self.assertAlmostEqual(float(twist["value"]), 3.3)
        self.assertTrue(actual["TSP.MessageInfo#1"]["header"])
        values = samples.export(samples.message_pool(self.descriptors), actual)
        self.assertEqual(
            values["KN.TransitionAttributesArchive#9"]["value"], {"9": "33335340"}
        )
        self.assertEqual(
            values["TST.TileRowInfo#8"],
            {
                "field": "TST.TileRowInfo#8",
                "app": "numbers",
                "hex": "4001",
                "wire": 0,
                "value": {"8": True},
            },
        )
        self.assertIn("TSP.MessageInfo#1", values)
        self.assertIn("TSCH.ChartArchive#10002", values)
        self.assertNotIn("TSK.AnnotationAuthorArchive#1", values)
        self.assertTrue(
            all(key in values for key, v in actual.items() if v["wire"] != 2)
        )

    def test_partial_messages_preserve_types_and_exclude_opaque_contents(self):
        pool = samples.message_pool(self.descriptors)
        self.assertEqual(
            samples.fragment(pool, "TST.TileRowInfo#8", field(8, 0)), {"8": False}
        )
        self.assertEqual(
            samples.fragment(pool, "TST.TileRowInfo#7", field(7, b"\xff\xff")),
            {"7": "ffff"},
        )
        large = (1 << 64) - 1
        raw = field(2, field(5, uint(large) + uint(7)))
        self.assertEqual(
            samples.fragment(pool, "TSP.ArchiveInfo#2", raw),
            {"2": [{"5": [str(large), "7"]}]},
        )
        self.assertIsNone(
            samples.fragment(pool, "TSP.DataInfo#6", field(6, b"bookmark"))
        )
        self.assertIsNone(
            samples.fragment(pool, "TSP.MessageInfo#4", field(4, field(8, b"name")))
        )
        self.assertIsNone(
            samples.fragment(
                pool, "TSP.ArchiveInfo#2", field(2, field(1999, b"unknown"))
            )
        )
        with self.assertRaisesRegex(ValueError, "invalid example"):
            samples.fragment(pool, "TSP.ArchiveInfo#2", b"\x12\x02\x08")

    def test_export_and_compare_samples(self):
        with (
            tempfile.TemporaryDirectory() as folder,
            patch.object(samples, "compile_descriptors", return_value=self.descriptors),
        ):
            path = Path(folder) / "samples.jsonl"
            desc = path.with_suffix(".pb")
            self.assertEqual(samples.main(["--descriptors", str(desc)]), 0)
            self.assertEqual(
                desc.read_bytes(),
                self.descriptors.SerializeToString(deterministic=True),
            )
            raw = field(8, 1)
            address = "TST.TileRowInfo#8"
            data = {
                address: {
                    "source": "numbers/fields.iwa",
                    "member": "Document.iwa",
                    "message_index": 0,
                    "object": 7,
                    "header": False,
                    "offset": 100,
                    "size": len(raw),
                    "wire": 0,
                    "hex": raw.hex(),
                }
            }
            with (
                patch.object(samples, "native_examples", return_value=data),
                patch.object(samples, "read", return_value=[record(7, 6002, raw)]),
                patch.object(
                    schema.Schema, "from_descriptors", return_value=self.catalog
                ),
            ):
                self.assertEqual(samples.main([str(path)]), 0)
                row = json.loads(path.read_bytes())
                self.assertEqual(row["value"], {"8": True})
                self.assertEqual(row["hex"], raw.hex())
                with redirect_stderr(io.StringIO()):
                    self.assertEqual(samples.main([str(path)]), 1)
                self.assertEqual(json.loads(path.read_bytes()), row)
                with redirect_stdout(io.StringIO()):
                    self.assertEqual(samples.main(["--check", str(path)]), 0)
                data[address]["size"] += 1
                with self.assertRaisesRegex(ValueError, "location changed"):
                    samples.export(samples.message_pool(self.descriptors), data)

    def test_compare_rejects_duplicates_and_keeps_json_types_distinct(self):
        row = '{"field":"TST.TileRowInfo#8","value":{"8":true}}\n'
        expected = {"TST.TileRowInfo#8": json.loads(row)}
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "results.jsonl"
            for text, reason in [
                (row.replace("true", "1"), "different value"),
                (row.replace("true", 'false,"8":true'), "duplicate JSON key"),
                (row + row, "duplicate result"),
                (row.replace("#8", "#9"), "unexpected"),
                ("", "missing result"),
                ("[]", "needs a field"),
            ]:
                path.write_text(text, encoding="utf-8")
                with self.assertRaisesRegex(ValueError, reason):
                    samples.compare(expected, path)
            path.write_text(row, encoding="utf-8")
            with (
                patch.object(samples, "MAX_BYTES", 3),
                self.assertRaisesRegex(ValueError, "size limit"),
            ):
                samples.compare(expected, path)

    def test_source_built_packages_have_well_formed_fields(self):
        paths = [FIXTURES / name for name in sorted(examples.SOURCE_BUILT)]
        self.invoke("inventory", "--check", *paths)

    def test_field_examples_only_show_key_and_length_for_delimited_values(self):
        value = b"Never embed this title"
        payload = field(37, value)
        native = inventory.Inventory(self.catalog, collect_examples=True)
        native.add([record(311, 5, payload)], "keynote")
        first = native.field_examples["KN.SlideArchive", 37]
        self.assertEqual(first["offset"], 100)
        self.assertEqual(first["size"], len(payload))
        self.assertIsNone(first["value"])
        self.assertEqual(bytes.fromhex(first["hex"]), payload[: -len(value)])
        self.assertNotIn(value.decode(), str(first))

    def test_example_search_requires_the_native_fixture_tree(self):
        with (
            tempfile.TemporaryDirectory() as tmp,
            patch.object(examples, "ROOT", Path(tmp)),
            self.assertRaisesRegex(ValueError, "no example files"),
        ):
            examples.native_examples(self.catalog)

    @unittest.skipUnless(find_spec("markdown"), "install Markdown to export HTML")
    def test_html_field_examples_are_opt_in_and_plain_data(self):
        data = {"TSP.Reference#1": {"member": "</script><p>example</p>"}}
        with (
            tempfile.TemporaryDirectory() as tmp,
            patch.object(cli, "native_examples", return_value=data) as files,
        ):
            path = Path(tmp) / "reference.html"
            self.invoke("html", path, "--examples")
            files.assert_called_once_with(self.catalog)
            text = path.read_text(encoding="utf-8")
        embedded = text.split('id="catalog">', 1)[1].split("</script>", 1)[0]
        self.assertNotIn("<", embedded)
        self.assertEqual(json.loads(embedded)["examples"], data)

    def test_declarations_include_nested_fields_extensions_and_enums(self):
        def counts(node):
            total = len(node.extension) + len(getattr(node, "field", ()))
            enums = len(node.enum_type)
            for child in getattr(node, "message_type", ()) or getattr(
                node, "nested_type", ()
            ):
                inner, kinds = counts(child)
                total += inner
                enums += kinds
            return total, enums

        fields, enums = zip(*(counts(file) for file in self.descriptors.file))
        self.assertEqual(
            sum(fields), sum(len(m.fields) for m in self.catalog.messages.values())
        )
        self.assertEqual(sum(enums), len(self.catalog.enums))
        ext = self.catalog.messages["TSP.DataAttributes"].fields[100]
        self.assertEqual(ext.extension, "TSD.ImageDataAttributes.image_data_attributes")
        self.assertIn("Formula function 168 SUM", self.invoke("search", "168"))
        address = "TSCH.ChartArchive#1"
        for query in (address, "." + address.lower(), "TSCH.ChartArchive.chart_type"):
            self.assertEqual(
                self.invoke("search", query).splitlines(),
                ["TSCH.ChartArchive#1 chart_type (TSCH.ChartType)"],
            )
        self.assertEqual(self.invoke("search", address + "99999"), "")
        self.assertEqual(self.catalog.resolve("10024"), "TSWP.DropCapStyleArchive")
        self.assertIn("ambiguous", self.invoke("schema", "1", expected=1))
        self.assertIn(
            "TN.DocumentArchive", self.invoke("schema", "1", "--app", "numbers")
        )
        self.assertIn(
            "KN.DocumentArchive", self.invoke("schema", "1", "--app", "keynote")
        )
        self.assertIn(
            "unknown schema", self.invoke("schema", "1", "--app", "pages", expected=1)
        )
        self.assertIn(
            "no field", self.invoke("schema", "TST.TileRowInfo#9999", expected=1)
        )
        result = json.loads(self.invoke("schema", ".TST.TileRowInfo#8", "--json"))
        (item,) = result["fields"]
        self.assertEqual((item["name"], item["basis"]), ("has_wide_offsets", "Native"))
        self.assertEqual(item["key_hex"], "40")
        self.assertEqual(schema.key_bytes(18, 2), "92 01")
        for message in self.catalog.messages.values():
            for field in message.fields.values():
                entry = field.describe()
                key, end = wire.varint(bytes.fromhex(entry["key_hex"]), 0)
                self.assertEqual(divmod(key, 8), (field.number, entry["wire"]))
                self.assertEqual(end, len(entry["key_hex"].split()))
                self.assertEqual("alternate_key_hex" in entry, field.packable)
        self.assertTrue(item["meaning"])
        self.assertRegex(item["source"], r"\.proto:\d+$")

    def test_property_changes_link_masks_and_only_known_stored_fields(self):
        messages = self.catalog.messages
        mapped = 0
        missing = set()
        for name, message in messages.items():
            if not name.endswith("PropertyChangeSetArchive"):
                continue
            for tag, item in message.fields.items():
                if item.name == "super" or item.name.endswith("_undefined"):
                    continue
                with self.subTest(group=name, operation=item.name):
                    mask = message.fields[tag + 1]
                    self.assertEqual(mask.name, item.name + "_undefined")
                    self.assertEqual(mask.type, "bool")
                    self.assertEqual(mask.related, [f"{name}#{tag}"])
                    self.assertEqual(item.related[0], f"{name}#{tag + 1}")
                    self.assertEqual(item.basis, "Layout")
                    if len(item.related) == 1:
                        missing.add(item.name)
                        continue
                    target, number = item.related[1].split("#")
                    self.assertIn(
                        f"{name}#{tag}", messages[target].fields[int(number)].related
                    )
                    mapped += 1
        self.assertEqual(mapped, 670)
        self.assertEqual(
            missing,
            {
                "font_size_delta",
                "list_classic_text_indent_array",
                "type",
                "header_row_verticals_visible",
                "header_col_horizontals_visible",
                "footer_verticals_visible",
            },
        )
        for group, tag, target in [
            ("TSWPSOS.CharacterStyle", 9, "TSWP.CharacterStylePropertiesArchive#1"),
            (
                "TSCHSOS.ChartSeriesStyle",
                23,
                "TSCH.Generated.ChartSeriesStyleArchive#7",
            ),
            (
                "TSCHSOS.ChartSeriesNonStyle",
                33,
                "TSCH.Generated.ChartSeriesNonStyleArchive#2",
            ),
            ("TSTSOS.TableStyle", 51, "TST.TableStylePropertiesArchive#36"),
            (
                "KNSOS.MotionBackgroundStyle",
                41,
                "KN.MotionBackgroundStylePropertiesArchive#16",
            ),
        ]:
            key = f"{group}PropertyChangeSetArchive#{tag}"
            item = json.loads(self.invoke("schema", key, "--json"))["fields"][0]
            self.assertIn(target, item["related"])
            self.assertIn(target, self.invoke("schema", key))
        self.assertEqual(
            messages["TST.TableStylePropertiesArchive"].fields[36].basis, "Native"
        )

    def test_chart_keys_depend_on_the_property_owner_and_role(self):
        messages = self.catalog.messages
        axis = "TSCH.Generated.ChartAxisGenericPropertyMapArchive"
        choices = messages[axis].fields[13].related
        self.assertEqual(
            choices,
            [
                "TSCH.Generated.ChartAxisStyleArchive#12",
                "TSCH.Generated.ChartAxisStyleArchive#13",
            ],
        )
        associations = {}
        keys = 0
        for name, message in messages.items():
            if not name.endswith("GenericPropertyMapArchive"):
                continue
            for tag, key in message.fields.items():
                keys += 1
                self.assertTrue(key.related, key.name)
                for address in key.related:
                    self.assertNotIn(address, associations)
                    associations[address] = key.name
                    target, number = address.split("#")
                    item = messages[target].fields[int(number)]
                    self.assertIn(f"{name}#{tag}", item.related)
                    self.assertEqual((item.type, item.label), (key.type, key.label))
        self.assertEqual((keys, len(associations)), (189, 366))
        self.assertEqual(
            associations["TSCH.Generated.ChartStyleArchive#2"],
            "tschchartinfo3dlightingpackage",
        )
        self.assertEqual(
            associations["TSCH.Generated.ChartAxisNonStyleArchive#2"],
            "tschchartaxis1_0numberformat",
        )

    def test_legacy_chart_fields_preserve_format_boundaries(self):
        messages = self.catalog.messages
        converted = set()
        pairs = 0
        for name, message in messages.items():
            if not name.startswith("TSCH.PreUFF."):
                continue
            for tag, old in message.fields.items():
                for address in old.related:
                    target, number = address.split("#")
                    current = messages[target].fields[int(number)]
                    self.assertIn(f"{name}#{tag}", current.related)
                    self.assertEqual(
                        old.name.replace("_", ""), current.name.replace("_", "")
                    )
                    pairs += 1
                    if current.type != old.type:
                        self.assertIn("Convert", old.meaning)
                        converted.add((name, tag))
        self.assertEqual(pairs, 261)
        self.assertEqual(
            converted,
            {
                ("TSCH.PreUFF.ChartAxisNonStyleArchive", 13),
                ("TSCH.PreUFF.ChartSeriesNonStyleArchive", 10),
                ("TSCH.PreUFF.ChartSeriesNonStyleArchive", 52),
                ("TSCH.PreUFF.ChartSeriesNonStyleArchive", 90),
            },
        )
        self.assertFalse(
            messages["TSCH.PreUFF.ChartNonStyleArchive"].fields[320].related
        )

    def test_false_reset_and_undefined_have_distinct_encodings(self):
        name = "TSWPSOS.CharacterStylePropertyChangeSetArchive"
        for encoded, expected in [
            (
                "4a 06 0a 04 08 00 10 00",
                [("value#1[0]", "false"), ("unset#2[0]", "false")],
            ),
            (
                "4a 06 0a 04 08 00 10 01",
                [("value#1[0]", "false"), ("unset#2[0]", "true")],
            ),
            ("50 01", [("bold_undefined#10[0]", "true")]),
        ]:
            observed = wire.leaves(self.catalog, name, bytes.fromhex(encoded), 0)
            self.assertEqual(
                [(v.path.split(".")[-1], v.value) for v in observed], expected
            )

    def test_inventory_includes_nested_and_packed_fields_once_per_wire_occurrence(self):
        body = field(1, 11) + field(2, 2) + field(3, field(1, 1) + field(2, 6))
        header = ref(77) + info(6005, len(body), field(5, uint(300) + uint(20)))
        header += info(0, 2, field(7, 0))
        data = section(header, body + field(2, 3))
        records = list(archive.records("Table.iwa", data))
        with patch.object(cli, "read", return_value=records):
            summary, *rows = self.rows("inventory", "table.iwa", "--check", "--fields")
        self.assertEqual(summary["records"], 2)
        self.assertEqual(summary["headers"], 1)
        self.assertEqual(summary["decoded"], 2)
        self.assertEqual(summary["issues"], 0)
        self.assertEqual(summary["unique_fields"], len(rows))
        self.assertEqual(sum(summary["basis"].values()), len(rows))
        counts = {(row["owner"], row["tag"]): row["count"] for row in rows}
        self.assertEqual(counts["TST.TableDataList", 2], 2)
        self.assertEqual(counts["TST.TableDataList.ListEntry", 1], 1)
        self.assertEqual(counts["TSP.MessageInfo", 5], 1)

    def test_observations_separate_omission_empty_values_and_partial_updates(self):
        stats = inventory.Inventory(self.catalog, observations=True)
        stats.add(
            [
                record(2, 2001, field(3, b"") + field(3, b"hidden text")),
                record(3, 2001, b""),
            ],
            "pages",
        )
        stats.add([record(4, 2001, b"")], "numbers")
        delta = record(5, 0, field(3, b"ignored partial update"))
        delta.base_type = 2001
        stats.add([delta], "pages")
        item = next(
            row
            for row in stats.rows(True)
            if row.get("owner") == "TSWP.StorageArchive"
            and row.get("tag") == 3
            and row["kind"] == "field"
        )
        self.assertEqual(item["count"], 3)
        self.assertEqual(
            item["observations"]["pages"],
            {
                "messages": 2,
                "present": 1,
                "omitted": 1,
                "occurrences": 2,
                "items": 2,
                "empty": 1,
            },
        )
        self.assertEqual(item["observations"]["numbers"]["omitted"], 1)
        self.assertNotIn("hidden text", str(item))

    def test_observations_keep_zero_values_and_count_packed_items(self):
        stats = inventory.Inventory(self.catalog, observations=True)
        # Use both encodings, an empty packed field, and an unknown enum number.
        name = "TSCE.SpanningDependenciesArchive"
        data = field(2, 1) + field(2, bytes([0, 1, 98])) + field(2, b"")
        data += field(1, 0) + field(1, bytes([2, 3]))
        stats._walk(name, data, 0, {}, app="keynote")
        samples = stats.observations.describe(self.catalog, name, 2)["keynote"]
        self.assertEqual(
            (samples["present"], samples["occurrences"], samples["packed"]), (1, 3, 2)
        )
        self.assertEqual(samples["items"], 4)
        self.assertEqual(samples["unknown_codes"], 1)
        self.assertEqual(
            [(r["name"], r["count"]) for r in samples["codes"]],
            [("DEFAULT", 1), ("INCLUDE_HEADERS", 2)],
        )
        columns = stats.observations.describe(self.catalog, name, 1)["keynote"]
        self.assertEqual((columns["zero"], columns["items"]), (1, 3))

    def test_observations_report_false_values_by_application(self):
        records = [
            record(
                77, 6002, field(5, field(8, 0)) + field(5, b"") + field(5, field(8, 1))
            )
        ]
        with patch.object(cli, "read", return_value=records):
            args = ["inventory", "input.iwa", "--app", "numbers", "--observations"]
            rows = self.rows(*args)
            text = self.invoke(*args)
        row = next(row for row in rows if row.get("name") == "has_wide_offsets")
        sample = row["observations"]["numbers"]
        self.assertEqual(
            (sample["false"], sample["true"], sample["omitted"]), (1, 1, 1)
        )
        self.assertIn("numbers 2/3 present", text)
        self.assertIn("1 false", text)

    def test_observations_count_signed_zero_and_preserve_wrong_wire_presence(self):
        name = "KN.TransitionAttributesArchive"
        data = b"\x4d" + struct.pack("<f", -0.0)
        stats = inventory.Inventory(self.catalog, observations=True)
        for body in (data, b"", field(9, 1)):
            stats._walk(name, body, 0, {}, app="keynote")
        sample = stats.observations.describe(self.catalog, name, 9)["keynote"]
        self.assertEqual((sample["zero"], sample["wrong_wire"]), (1, 1))
        self.assertEqual((sample["present"], sample["omitted"]), (2, 1))

    def test_inventory_preserves_unknowns_and_reports_incompatible_data(self):
        records = [
            record(42, 6005, field(1, 65535) + field(90, 1) * 2),
            record(43, 2001, field(3, b"\xff") + field(3, 4)),
            record(44, 99991, b"\x80"),
        ]
        with patch.object(cli, "read", return_value=records):
            summary, *rows = self.rows("inventory", "sample.iwa")
            self.assertIn(
                "incompatible",
                self.invoke("inventory", "sample.iwa", "--check", expected=1),
            )
        issues = {row["reason"]: row for row in rows}
        self.assertEqual(summary["decoded"], 2)
        self.assertEqual(issues["unknown_enum"]["observed"], 65535)
        self.assertEqual(issues["unknown_type"]["observed"], 99991)
        self.assertEqual(issues["missing_required"]["tag"], 2)
        self.assertEqual(issues["unknown_tag"]["count"], 2)
        self.assertEqual(issues["wrong_wire"]["observed"], 0)
        self.assertEqual(issues["invalid_utf8"]["first"]["offset"], 100)
        with patch.object(cli, "read", return_value=records[-1:]):
            self.invoke("inventory", "detached.iwa", "--check")

    def test_inventory_rejects_broken_packing_and_bounds_distinct_issues(self):
        with patch.object(
            cli, "read", return_value=[record(9, 6316, field(26, b"\x00"))]
        ):
            self.assertIn(
                "need 8 bytes", self.invoke("inventory", "bad.iwa", expected=1)
            )
        with (
            patch.object(
                cli,
                "read",
                return_value=[record(9, 2001, field(99, 1) + field(100, 1))],
            ),
            patch("tools.iwork.inventory.MAX_ISSUES", 1),
        ):
            self.assertIn(
                "too many distinct", self.invoke("inventory", "many.iwa", expected=1)
            )

    def test_inventory_separates_app_specific_roots_across_inputs(self):
        summary, *rows = self.rows(
            "inventory",
            FIXTURES / "numbers/basic.numbers",
            FIXTURES / "keynote/basic.key",
            FIXTURES / "pages/basic.pages",
            "--fields",
            "--check",
        )
        self.assertEqual(summary["inputs"], {"numbers": 1, "pages": 1, "keynote": 1})
        owners = {row["owner"] for row in rows if row["kind"] == "field"}
        self.assertTrue(
            {"KN.DocumentArchive", "TN.DocumentArchive", "TP.DocumentArchive"} <= owners
        )

    def test_note_must_match_name_and_number_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            guide = Path(tmp) / "note.md"
            for name in ("has_wide_offsets", "wrong_name"):
                guide.write_text(
                    f"| `TST.TileRowInfo#8` | `{name}` | Native | flag |",
                    encoding="utf-8",
                )
                with self.assertRaisesRegex(ValueError, "invalid or duplicate"):
                    self.catalog.annotate(guide)

    def test_nested_offsets_duplicate_fields_and_unexpected_types(self):
        payload = field(2, field(5, uint(300) + uint(42)) + field(5, 2))
        first, second, third = wire.leaves(self.catalog, "TSP.ArchiveInfo", payload, 50)
        self.assertEqual((first.offset, first.size, first.value), (54, 2, "300"))
        self.assertEqual((second.offset, second.size, second.value), (56, 1, "42"))
        self.assertTrue(second.path.endswith(".object_references#5[0]+2"))
        self.assertTrue(third.path.endswith(".object_references#5[1]"))
        node = "TSCE.ASTNodeArrayArchive.ASTNodeArchive"
        payload = (
            ref(65535)
            + field(2, 168)
            + field(6, b"\xff")
            + field(3, b"x")
            + field(999, 2)
        )
        enum, func, string, mistyped, unknown = wire.leaves(
            self.catalog, node, payload, 0
        )
        self.assertEqual(enum.value, "65535 (unrecognized)")
        self.assertEqual(func.value, "168 (SUM)")
        self.assertIn("invalid UTF-8", string.value)
        self.assertIn("unexpected wire 2", mistyped.value)
        self.assertTrue(unknown.path.endswith(".unknown#999[0]"))
        with self.assertRaises(ValueError):
            list(wire.leaves(self.catalog, "TSP.MessageInfo", field(5, b"\x80"), 0))

    def test_compare_preserves_encoding_and_unknown_fields(self):
        def diff(a, b):
            left = ("TSP.Reference", a, 100)
            right = ("TSP.Reference", b, 200)
            return list(cli.changes(self.catalog, left, right, 8))

        a, b = ref(7), field(8, 2)
        self.assertFalse(diff(a, a))
        self.assertEqual(diff(a + b, b + a)[0][0], "encoding")
        self.assertIn("unknown#8", diff(a, a + b)[0][0])
        ((_, before, after),) = diff(a, b"\x08\x87\x00")
        self.assertEqual(before.value, after.value)
        self.assertEqual((before.size, after.size), (2, 3))

    def test_keynote_transition_examples_keep_inner_and_outer_field_numbers(self):
        chapter = (schema.GUIDE / "keynote.md").read_text(encoding="utf-8")
        prefix = "python3 -m tools.iwork decode KN.TransitionArchive "
        (example,) = [
            line[len(prefix) :].strip("'")
            for line in chapter.splitlines()
            if line.startswith(prefix)
        ]
        rows = self.rows("decode", "KN.TransitionArchive", example)
        self.assertEqual(rows[1]["value"], '"apple:magic-move-implied-motion-path"')
        rtl, fade, timing, text = rows[-4:]
        self.assertIn(
            "animationAttributes#8[0].writing_direction_is_rtl#16", rtl["path"]
        )
        self.assertIn("attributes#2[0].custom_text_delivery_type#16", text["path"])
        self.assertEqual(
            (rtl["offset"], rtl["value"], fade["value"]), (80, "false", "true")
        )
        self.assertEqual((text["offset"], text["value"].split()[0]), (87, "1"))
        self.assertIn("EaseInEaseOut", timing["value"])
        for data, value in [
            ("60 00", "false"),
            ("60 01", "true"),
            ("4d 33 33 53 40", "3.299999952316284"),
            ("95 01 00 00 80 3f", "1.0"),
        ]:
            (setting,) = self.rows("decode", "KN.TransitionAttributesArchive", data)
            self.assertEqual(setting["value"], value)
        self.assertEqual(self.rows("decode", "KN.TransitionAttributesArchive", ""), [])

    def test_worked_payloads_identify_style_references_textures_and_formula_nodes(self):
        for page, name, values in [
            ("keynote", "KN.SlideArchive", ["1221397", "1221395"]),
            (
                "charts",
                "TSD.FillArchive",
                ['"Rich Metal"', "1 (fillPropertyTypeArea)", "0"],
            ),
            (
                "formulas",
                "TSCE.ASTNodeArrayArchive.ASTNodeArchive",
                ["31 (UNKNOWN_FUNCTION_NODE)", '"TEXT"', "2"],
            ),
            (
                "formulas",
                "TSCE.VolatileDependenciesExpandedArchive",
                ["2", "1", "3", "5", "7"],
            ),
        ]:
            with self.subTest(page=page, message=name):
                chapter = (schema.GUIDE / (page + ".md")).read_text(encoding="utf-8")
                pattern = rf"^python3 -m tools\.iwork decode {re.escape(name)} '([0-9a-f ]+)'$"
                (raw,) = re.findall(pattern, chapter, re.MULTILINE)
                self.assertEqual(
                    [v["value"] for v in self.rows("decode", name, raw)], values
                )

    def test_chart_row_and_optional_string_examples(self):
        def examples(chapter):
            page = (schema.GUIDE / chapter).read_text(encoding="utf-8")
            return [
                bytes.fromhex(value)
                for value in re.findall(r"`((?:[\da-f]{2} )+[\da-f]{2})`", page)
            ]

        previous, current = examples("chart-compatibility.md")
        old_name = "TSCH.PreUFF.ChartGridArchive.ValueRow"
        (direct,) = wire.leaves(self.catalog, old_name, previous, 0)
        (wrapped,) = wire.leaves(self.catalog, "TSCH.GridRow", current, 0)
        self.assertEqual((direct.value, wrapped.value), ("1.0", "1.0"))
        self.assertEqual((direct.offset, wrapped.offset), (0, 2))
        self.assertTrue(wrapped.path.endswith(".value#1[0].numeric_value#1[0]"))

        data = b"".join(examples("package-records.md"))
        values = list(wire.leaves(self.catalog, "TSP.LargeStringArraySegment", data, 0))
        self.assertEqual([item.value for item in values], ["{}", '""', '"A"'])
        self.assertTrue(values[0].path.endswith(".elements#2[0]"))
        self.assertTrue(values[1].path.endswith(".elements#2[1].element#1[0]"))

    def test_decode_uses_the_declared_type_and_application(self):
        (row,) = self.rows("decode", 1, "0a 02 08 01", "--app", "numbers")
        self.assertEqual(row["path"], "TN.DocumentArchive.sheets#1[0].identifier#1[0]")
        self.assertEqual((row["offset"], row["value"]), (2, "1"))
        self.assertIn("ambiguous", self.invoke("decode", 1, "0801", expected=1))
        self.assertIn(
            "is an enum", self.invoke("decode", "TSCH.ChartType", "00", expected=1)
        )
        self.assertIn("unknown#99", self.invoke("decode", "TSP.Reference", "980601"))
        self.assertIn("hex", self.invoke("decode", "TSP.Reference", "xyz", expected=1))
        self.assertIn(
            "truncated", self.invoke("decode", "TSP.Reference", "08", expected=1)
        )
        self.assertIn("need", self.invoke("decode", "tile-cell", "0502", expected=1))

    @unittest.skipUnless(find_spec("markdown"), "install Markdown to export HTML")
    def test_standalone_reference_and_chapter_links(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "reference.html"
            self.invoke("html", path)
            result = path.read_text(encoding="utf-8")
            self.invoke("html", path, expected=1)
            self.assertEqual(result, path.read_text(encoding="utf-8"))
        data = result.split('id="catalog">', 1)[1].split("</script>", 1)[0]
        self.assertNotIn("<", data)
        reference = json.loads(data)
        self.assertFalse(reference["examples"])
        self.assertEqual(
            [item["name"] for item in reference["types"]], self.catalog.names()
        )
        chapters = reference["chapters"]
        # Deep links to a field require a table row in the rendered chapter.
        # A malformed Markdown separator leaves valid annotations inside prose.
        annotated = [
            (field.chapter, f"{name}#{tag}")
            for name, message in self.catalog.messages.items()
            for tag, field in message.fields.items()
            if field.chapter
        ]
        rendered = [
            (key, address)
            for key, chapter in chapters.items()
            for address in re.findall(
                r"<tr>\s*<td><code>([\w.]+#\d+)</code></td>\s*"
                r"<td><code>\w+</code></td>\s*<td>(?:Native|Layout)</td>",
                chapter["body"],
            )
        ]
        self.assertCountEqual(annotated, rendered)
        for key, chapter in chapters.items():
            if key != "index":
                self.assertIn(f'href="{key}.md"', chapters["index"]["body"])
            for url in re.findall(r'href="([^"]+)"', chapter["body"]):
                dest, _, anchor = url.partition("#")
                target = dest.removesuffix(".md") or key
                with self.subTest(source=key, url=url):
                    self.assertIn(target, chapters)
                    if anchor:
                        self.assertIn(f'id="{anchor}"', chapters[target]["body"])

    def test_diff_repeated_messages_and_selection(self):
        def stream(*values):
            payloads = [ref(i) for i in values]
            header = ref(1) + b"".join(info(99991, len(p)) for p in payloads)
            return frame(section(header, b"".join(payloads)))

        with tempfile.TemporaryDirectory() as tmp:
            before = Path(tmp) / "a.iwa"
            after = Path(tmp) / "b.iwa"
            before.write_bytes(stream(7, 9))
            after.write_bytes(stream(7, 10, 13))
            changed, added = self.rows("diff", before, after)
            self.assertEqual(changed["occurrence"], 1)
            self.assertEqual(changed["before"]["value"], "9")
            self.assertEqual(changed["after"]["value"], "10")
            self.assertEqual((added["change"], added["occurrence"]), ("added", 2))
            self.assertEqual(self.rows("diff", after, before)[-1]["change"], "removed")
            header = self.rows("inspect", after, "--header", "--find", ".type#1")
            self.assertEqual(len(header), 3)
            self.assertIn(
                "no messages", self.invoke("list", before, "--type", "1", expected=1)
            )

    def test_pages_view_state_and_text(self):
        pages = FIXTURES / "pages/basic.pages"
        self.assertIn(
            "pages document root",
            self.invoke("list", pages, "--app", "numbers", expected=1),
        )
        links = self.rows("links", pages, "--type", "10147")
        self.assertEqual([r["target_type"] for r in links], [10131, 10133])
        self.assertTrue(all(r["declared"] for r in links))
        (text,) = self.rows("inspect", pages, "--type", "2001", "--find", ".text#")
        self.assertEqual(text["path"], "TSWP.StorageArchive.text#3[0]")
        self.assertTrue(
            json.loads(text["value"]).startswith("Litchi native Pages fixture\n")
        )

    def test_document_resource_locators_do_not_become_zip_paths(self):
        for source, target, name, locator in [
            (
                "pages/audio-playback-native-resaved.pages",
                9,
                "tile_paper_medgray.jpg",
                "ginger/00b_theme/tile_paper_medgray",
            ),
            (
                "numbers/audio-playback-native-resaved.numbers",
                8,
                "tile_paper_medgray.jpeg",
                "ginger/00_theme/tile_paper_medgray",
            ),
        ]:
            args = ["links", FIXTURES / source, "--kind", "data", "--target", target]
            refs = self.rows(*args)
            self.assertTrue(refs)
            for item in refs:
                self.assertEqual(item["filename"], "")
                self.assertIsNone(item["materialized_length"])
                self.assertEqual(item["document_resource_locator"], locator)
                self.assertEqual(item["preferred_filename"], name)
            self.assertIn(f"locator {locator!r}", self.invoke(*args))

    def test_keynote_materialized_data_lengths_use_uncompressed_bytes(self):
        for name in ("basic.key", "pie-third-wedge-native.key"):
            path = FIXTURES / "keynote" / name
            records = archive.read(path)
            entries = {
                item["filename"]: item["materialized_length"]
                for r in records
                if r.type_id == 11006
                for _, item in links.asset_entries(r)
                if item["materialized_length"] is not None
            }
            with zipfile.ZipFile(path) as package:
                resources = {
                    info.filename.removeprefix("Data/"): info.file_size
                    for info in package.infolist()
                    if info.filename.startswith("Data/")
                }
            self.assertTrue(entries)
            self.assertEqual(entries, resources)
        for link in self.rows("links", path, "--kind", "data"):
            if link["status"] == "found" and link["materialized_length"] is not None:
                self.assertEqual(link["materialized_length"], entries[link["filename"]])

    def test_pivot_source_types_match_body_columns(self):
        path = FIXTURES / "numbers/pivot-all-summary-functions-native.numbers"
        types = self.rows(
            "inspect", path, "--object", 906378, "--find", "pivot_value_types"
        )
        kinds = [int(i["value"]) for i in types]
        self.assertEqual(kinds, [3, 3, 2])
        rows = self.rows("cells", path, "--model", 906378)
        self.assertEqual(len(rows), 39)
        for item in rows:
            self.assertEqual(item["kind"], kinds[item["column"]] if item["row"] else 3)

    def test_keynote_sparse_wedge_index_is_not_the_entry_ordinal(self):
        path = FIXTURES / "keynote/pie-third-wedge-native.key"
        size, index, obj = self.rows(
            "inspect", path, "--object", 2652612, "--find", "series_non_styles#19"
        )
        self.assertEqual((size["value"], index["value"]), ("3", "2"))
        self.assertIn("entries#2[0].index#1", index["path"])
        (target,) = self.rows(
            "links", path, "--object", 2652612, "--find", "series_non_styles#19"
        )
        self.assertEqual(
            (target["target"], target["target_type"]), (int(obj["value"]), 5029)
        )

    def test_numbers_field_descriptions_can_cover_multiple_links(self):
        path = FIXTURES / "numbers/basic.numbers"
        header = self.rows(
            "inspect",
            path,
            "--object",
            904538,
            "--header",
            "--find",
            "field_infos#4[3]",
        )
        self.assertEqual(
            [i["value"].split()[0] for i in header],
            ["70", "3", "0", "904725", "904701"],
        )
        columns, rows = self.rows(
            "links", path, "--object", 904538, "--find", ".filter_set#8"
        )
        self.assertIn("column_hidden_state_extent", columns["path"])
        self.assertIn("row_hidden_state_extent", rows["path"])
        for part, edge in zip(header[3:], [columns, rows]):
            self.assertEqual(
                (edge["target"], edge["target_type"]), (int(part["value"]), 6220)
            )

    def test_numbers_time_dependence_can_come_from_a_conditional_style(self):
        path = FIXTURES / "numbers/volatile-highlight-native.numbers"
        rows = self.rows("cells", path, "--resolve")
        self.assertEqual([i["cell"] for i in rows], ["A2", "A3", "A4"])
        for row in rows:
            slots = {i["name"]: i for i in row["slots"]}
            self.assertNotIn("formula_id", slots)
            self.assertEqual(
                slots["conditional_style_id"]["resolution"]["target"], 906613
            )
        rule = self.rows(
            "inspect", path, "--object", 906613, "--find", "AST_function_node_index"
        )
        self.assertIn("154 (TODAY)", [f["value"] for f in rule])
        time = self.rows(
            "inspect", path, "--object", 904990, "--find", "volatile_time_cells"
        )
        self.assertEqual([t["value"] for t in time], ["0", "1", "3"])
        rows = self.rows("owners", path, "--volatile")
        styles = next(row for row in rows if row["role"] == "conditional styles")
        self.assertEqual(
            styles["volatile"][0]["ranges"], [{"owner": 9, "range": "A2:A4"}]
        )
        self.assertIn("9!A2:A4", self.invoke("owners", path, "--volatile"))
        self.assertTrue(all("volatile" not in row for row in self.rows("owners", path)))

    def test_volatile_trigger_sets_are_distinct_from_cell_dependencies(self):
        path = FIXTURES / "numbers/volatile-functions.numbers"
        rows = self.rows("owners", path, "--volatile", "--model", 904538)
        grid = next(row for row in rows if row["role"] == "grid")
        self.assertEqual((grid["owner"], grid["object"]), (6, 904993))
        expected = {
            1: ["C29", "H29", "M2", "M29", "R2", "R29"],
            2: ["C2", "H2"],
            3: ["C17", "H17", "R17"],
            4: ["R11"],
            5: [],
            7: ["C11", "C14", "H11", "H14", "M8", "M11", "M14", "R8"],
        }
        self.assertEqual([v["tag"] for v in grid["volatile"]], list(expected))
        for group in grid["volatile"]:
            self.assertEqual(
                group["ranges"],
                [{"owner": 6, "range": a} for a in expected[group["tag"]]],
            )
        for cell, function in [
            ("C2", "RAND"),
            ("R11", "INDIRECT"),
            ("M14", "REFERENCE.NAME"),
        ]:
            text = self.invoke("cells", path, "--resolve", "--cell", cell)
            self.assertIn(f"({function})", text)

    def test_pages_finds_a_versioned_only_component(self):
        path = FIXTURES / "pages/chart-grid-replaced-native.pages"
        directory = self.rows("inspect", path, "--type", 11006)

        def values(pattern):
            return [
                item["value"] for item in directory if re.search(pattern, item["path"])
            ]

        self.assertNotIn("129", values(r"\.components#3\[\d+\]\.identifier#1"))
        self.assertEqual(
            values(r"\.versioned_external_references#18.*component_identifier#1"),
            ["129"],
        )
        self.assertEqual(values(r"\.versioned_components#11.*identifier#1\["), ["129"])
        self.assertEqual(
            values(r"\.versioned_components#11.*component_read_version#14"),
            ["2", "0", "0"],
        )
        (target,) = self.rows("list", path, "--object", 129)
        self.assertEqual(target["type"], 213)
        self.assertEqual(target["member"], "Index/AnnotationAuthorStorage.iwa")

    def test_slide_style_counts_a_nested_fill_once(self):
        path = FIXTURES / "keynote/chart-grid-replaced-native.key"
        fields = self.rows("inspect", path, "--object", 118)
        count = next(
            int(i["value"]) for i in fields if ".override_count#10" in i["path"]
        )
        properties = [
            i["path"].split(".slide_properties#11[0].")[1].split(".")[0]
            for i in fields
            if ".slide_properties#11[0]." in i["path"]
        ]
        self.assertGreater(len(properties), count)
        self.assertEqual(
            set(properties),
            {
                "fill#1[0]",
                "titlePlaceholderVisibility#4[0]",
                "bodyPlaceholderVisibility#5[0]",
            },
        )
        self.assertEqual(count, len(set(properties)))

    def test_keynote_drop_cap_references_not_in_header(self):
        links = self.rows("links", FIXTURES / "keynote/basic.key", "--type", "10024")
        self.assertEqual(len(links), 7)
        for link in links:
            self.assertEqual(link["name"], "TSWP.DropCapStyleArchive")
            self.assertEqual((link["target_type"], link["status"]), (401, "found"))
            self.assertFalse(link["declared"])

    def test_numbers_cell_formula_and_error_have_separate_storage(self):
        path = FIXTURES / "numbers/cell-value-native.numbers"
        (item,) = self.rows("cells", path, "--resolve", "--cell", "B7")
        (slot,) = item["slots"]
        self.assertEqual((item["kind"], slot["name"]), (8, "formula_id"))
        self.assertIn("DIVISION_NODE", slot["resolution"]["fields"][-1]["value"])
        first, second = item["diagnostics"]
        self.assertEqual((first["flavor"], second["error"]), (1, 5))
        records = {r.identifier: r for r in archive.read(path)}
        for diagnostic in (first, second):
            owner = records[diagnostic["object"]]
            self.assertEqual(owner.type_id, 4008)
            self.assertEqual(owner.member, diagnostic["member"])
            start = diagnostic["offset"] - owner.offset
            (entry,) = wire.tokens(owner.payload[start : start + diagnostic["size"]])
            self.assertEqual(entry.tag, diagnostic["entry"])

    def test_numbers_active_format_comes_from_the_selector(self):
        for name, address, marker, primary in [
            ("value-after-text", "A1", "0x0080", "number_format_id"),
            ("text-formula-with-number", "H6", "0x0001", "text_format_id"),
            ("tiled-controls", "C260", "0x0080", "number_format_id"),
        ]:
            path = FIXTURES / f"numbers/{name}.numbers"
            (cell,) = self.rows("cells", path, "--resolve", "--cell", address)
            self.assertEqual(cell["explicit"], marker)
            slots = {s["name"]: s for s in cell["slots"] if "format_role" in s}
            self.assertEqual(set(slots), {"number_format_id", "text_format_id"})
            for key, expected in [
                ("number_format_id", "256"),
                ("text_format_id", "260"),
            ]:
                slot = slots[key]
                self.assertEqual(
                    slot["format_role"], "primary" if key == primary else "secondary"
                )
                self.assertEqual(slot["resolution"]["fields"][0]["value"], expected)

    def test_boolean_format_is_independent_of_the_control(self):
        path = FIXTURES / "numbers/literal-if.numbers"
        for address, display_type, control in (("B2", "263", True), ("E3", "1", False)):
            (cell,) = self.rows("cells", path, "--resolve", "--cell", address)
            slots = {slot["name"]: slot for slot in cell["slots"]}
            self.assertEqual((cell["kind"], slots["format_kind"]["value"]), (6, 6))
            self.assertEqual("control_id" in slots, control)
            self.assertEqual("formula_id" in slots, not control)
            boolean = slots["boolean_format_id"]
            self.assertEqual(boolean["bit"], 18)
            (entry,) = boolean["resolution"]["fields"]
            self.assertEqual(entry["value"], display_type)

    def test_numbers_controls_keep_decimal_text_and_menu_items_separate(self):
        path = FIXTURES / "numbers/tiled-controls.numbers"
        (cell,) = self.rows("cells", path, "--resolve", "--cell", "C260")
        self.assertEqual((cell["row"], cell["column"], cell["size"]), (3, 2, 44))
        self.assertEqual((cell["kind"], cell["explicit"]), (2, "0x0080"))
        number, control, family, numeric, text = cell["slots"]
        self.assertEqual([s["offset"] for s in cell["slots"]], [12, 28, 32, 36, 40])
        self.assertEqual((number["value"], family["value"]), ("2", 1))
        self.assertEqual(
            [
                (s["resolution"]["fields"][0]["value"], s["resolution"]["refcount"])
                for s in (numeric, text)
            ],
            [("256", 5), ("260", 1)],
        )
        spec = control["resolution"]
        self.assertEqual((spec["list_type"], spec["interaction"]), (12, "pop-up menu"))
        menu = spec["menu"]
        self.assertEqual([i["kind"] for i in menu["items"]], [1, 5, 5, 5])
        self.assertEqual(
            [i.get("text") for i in menu["items"]], [None, "Item 1", "Item 2", "Item 3"]
        )
        (link,) = self.rows("links", path, "--object", spec["list"])
        self.assertEqual((link["target"], link["target_type"]), (menu["target"], 6206))
        self.assertEqual(link["target_name"], "TST.PopUpMenuModel")
        self.assertTrue(link["declared"])
        values = self.rows("inspect", path, "--type", 6206, "--find", "cell_value_type")
        self.assertEqual([v["value"].split()[0] for v in values], ["1", "5", "5", "5"])
        summary, *issues = self.rows("inventory", path, "--check")
        self.assertEqual(summary["inputs"], {"numbers": 1})
        self.assertEqual(
            {(i["reason"], i["observed"]) for i in issues},
            {("unknown_type", 219), ("unknown_type", 6283)},
        )
        markers = [i for i in self.rows("links", path, "--type", 12026) if "role" in i]
        self.assertEqual(
            {i["role"] for i in markers},
            {"document selection marker", "control selection marker"},
        )
        self.assertTrue(
            all(i["target_size"] == 0 and i["target_name"] is None for i in markers)
        )

    def test_numbers_control_codes_and_displayed_choice(self):
        cells = self.rows(
            "cells", FIXTURES / "numbers/mixed-controls.numbers", "--resolve"
        )
        controls = {
            cell["cell"]: slot["resolution"]["interaction"]
            for cell in cells
            for slot in cell["slots"]
            if slot["name"] == "control_id"
        }
        self.assertEqual(
            controls,
            {
                "B1": "checkbox",
                "C1": "slider",
                "D1": "stepper",
                "E1": "rating",
                "F1": "pop-up menu",
            },
        )
        (cell,) = self.rows(
            "cells",
            FIXTURES / "numbers/tiled-popup.numbers",
            "--resolve",
            "--cell",
            "C260",
        )
        string, control, family, text = cell["slots"]
        self.assertEqual((cell["kind"], family["value"], text["offset"]), (3, 5, 24))
        self.assertEqual(string["resolution"]["text"], "Choice B")
        self.assertEqual(control["resolution"]["menu"]["items"][1]["text"], "Choice B")

    def test_menu_resolution_is_bounded_and_requires_one_model(self):
        model = record(1, 6001, field(4, field(21, ref(8))))
        spec = field(1, 7) + field(6, ref(6))
        entry = field(3, field(1, 7) + field(2, 1) + field(12, spec))
        owner = record(8, 6005, field(1, 12) + entry)

        def resolve(*models):
            catalog = lists.DataLists([model, owner, *models], self.catalog)
            return catalog.resolve(1, {"name": "control_id", "value": 7})["menu"]

        popup = record(6, 6206, field(2, field(1, 1)) * (lists.MAX_PREVIEW + 1))
        answer = resolve(popup)
        self.assertTrue(answer["truncated"])
        self.assertEqual(len(answer["items"]), lists.MAX_PREVIEW)
        self.assertEqual(resolve()["status"], "missing or ambiguous menu")
        self.assertEqual(resolve(popup, popup)["status"], "missing or ambiguous menu")
        self.assertEqual(
            resolve(record(6, 6002, b""))["status"], "unexpected menu type"
        )
        with self.assertRaisesRegex(ValueError, "invalid menu item"):
            resolve(record(6, 6206, field(2, 1)))

    def test_selection_roles_require_position_and_empty_payload(self):
        path = field(24, b"".join(field(1, ref(i)) for i in range(2, 8)))
        owner = record(1, 12026, path)

        def roles(first, prior, last):
            records = [
                owner,
                record(2, 219, first),
                record(6, prior, b""),
                record(7, 6283, last),
            ]
            targets = links.index_targets(records, "numbers")
            return [
                link["role"]
                for link in links.references(
                    self.catalog, owner, "TN.UIStateArchive", targets, 16
                )
                if "role" in link
            ]

        self.assertEqual(
            roles(b"", 6030, b""),
            ["document selection marker", "control selection marker"],
        )
        self.assertEqual(roles(field(1, 1), 6000, b""), [])
        self.assertEqual(roles(b"", 6030, field(1, 1)), ["document selection marker"])

    def test_numbers_custom_text_list(self):
        path = FIXTURES / "numbers/custom-text-native.numbers"
        (item,) = self.rows("cells", path, "--resolve", "--cell", "b2")
        text, kind, style = item["slots"]
        self.assertEqual(text["resolution"]["text"], "Orchid")
        self.assertEqual((kind["name"], kind["value"]), ("format_kind", 5))
        self.assertEqual((style["name"], style["offset"]), ("text_format_id", 20))
        self.assertIn("custom_uid#41", style["resolution"]["fields"][1]["path"])


if __name__ == "__main__":
    unittest.main()
