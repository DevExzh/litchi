"""Read IWA records from a package without extracting any files."""

from __future__ import annotations

import io
import zipfile
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path

from .blocks import expand
from .wire import take, tokens, varint

MAX_BYTES = 64 << 20
MAX_MEMBERS = 8192
MAX_RECORDS = 100_000


@dataclass
class Record:
    member: str
    identifier: int | None
    type_id: int
    header_offset: int
    header: bytes
    offset: int
    payload: bytes
    index: int
    base_type: int | None = None
    message_info: bytes = b""

    @property
    def schema_type(self) -> int:
        """A top-level type-zero difference has the shape of its named base."""
        return self.type_id or self.base_type or 0


def unpack(data: bytes, remaining: int) -> bytes:
    try:
        from snappy import UncompressError, uncompress
    except ImportError:
        uncompress = None

    out = bytearray()
    pos = frames = 0
    while pos < len(data):
        frames += 1
        if frames > MAX_RECORDS:
            raise ValueError("too many Snappy frames")
        header, pos = take(data, pos, 4)
        if header[0] != 0:
            raise ValueError(f"unsupported IWA frame {header[0]} at {pos - 4}")
        raw, pos = take(data, pos, int.from_bytes(header[1:], "little"))
        size, width = varint(raw, 0)
        if width > 5 or size > remaining - len(out):
            raise ValueError("invalid or oversized Snappy block")
        if uncompress is None:
            chunk = expand(raw, width, size)
        else:
            try:
                chunk = uncompress(raw)
            except UncompressError as exc:
                raise ValueError("invalid Snappy block") from exc
        if len(chunk) != size:
            raise ValueError("Snappy block length mismatch")
        out.extend(chunk)
    return bytes(out)


def records(member: str, data: bytes) -> Iterator[Record]:
    pos = 0
    while pos < len(data):
        size, start = varint(data, pos)
        header, pos = take(data, start, size)
        identifier = None
        messages = []
        for token in tokens(header):
            if token.tag == 1:
                if token.wire != 0 or identifier is not None:
                    raise ValueError(f"ambiguous archive identifier at {start}")
                identifier = token.value
            if token.tag != 2:
                continue
            if token.wire != 2:
                raise ValueError(f"invalid MessageInfo at {start}")
            if len(messages) >= MAX_RECORDS:
                raise ValueError("too many messages in one IWA header")
            info = {}
            has_path = False
            for part in tokens(token.value):
                if part.tag == 9:
                    has_path = True
                if part.tag in (1, 3, 7):
                    if part.wire != 0 or part.tag in info or part.value >= 1 << 32:
                        raise ValueError(
                            f"invalid MessageInfo field {part.tag} at {start}"
                        )
                    info[part.tag] = part.value
            if 1 not in info or 3 not in info:
                raise ValueError(f"missing MessageInfo type or length at {start}")
            # Preserve the physical type. A type-zero difference targeting a
            # nested field may use a different schema from the base payload.
            base = None
            if not info[1] and not has_path and 7 in info and info[7] < len(messages):
                base = messages[info[7]][0] or None
            messages.append((info[1], info[3], base, token.value))
        if not messages:
            raise ValueError(f"archive without MessageInfo at {start}")
        for index, (type_id, length, base, descriptor) in enumerate(messages):
            payload, end = take(data, pos, length)
            yield Record(
                member,
                identifier,
                type_id,
                start,
                header,
                pos,
                payload,
                index,
                base,
                descriptor,
            )
            pos = end


def zip_members(source, nested=False) -> Iterator[tuple[str, bytes]]:
    with zipfile.ZipFile(source) as archive:
        entries = archive.infolist()
        if len(entries) > MAX_MEMBERS:
            raise ValueError("too many ZIP members")
        names = {entry.filename for entry in entries}
        if len(names) != len(entries):
            raise ValueError("duplicate ZIP member")
        components = [e for e in entries if e.filename.endswith(".iwa")]
        if "Index.zip" in names:
            if nested or components:
                raise ValueError("mixed or recursive Index.zip")
            if archive.getinfo("Index.zip").file_size > MAX_BYTES:
                raise ValueError("Index.zip exceeds size limit")
            yield from zip_members(io.BytesIO(archive.read("Index.zip")), nested=True)
            return
        if sum(e.file_size for e in components) > MAX_BYTES:
            raise ValueError("IWA members exceed size limit")
        for entry in sorted(components, key=lambda e: e.filename):
            yield entry.filename, archive.read(entry)


def file_bytes(path: Path) -> bytes:
    if path.is_symlink() or not path.is_file():
        raise ValueError(f"expected regular file {path}")
    with path.open("rb") as stream:
        data = stream.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError(f"{path.name} exceeds size limit")
    return data


def members(path: Path) -> Iterator[tuple[str, bytes]]:
    if path.is_symlink():
        raise ValueError("symbolic link at input path")
    if path.is_dir():
        index, packed = path / "Index", path / "Index.zip"
        if (
            index.is_symlink()
            or packed.is_symlink()
            or index.exists() == packed.exists()
        ):
            raise ValueError("expected one regular Index.zip or Index/ directory")
        if packed.exists():
            yield from zip_members(io.BytesIO(file_bytes(packed)), nested=True)
            return
        pending = [index]
        count = 0
        while pending:
            folder = pending.pop()
            for entry in folder.iterdir():
                count += 1
                if count > MAX_MEMBERS or entry.is_symlink():
                    raise ValueError("too many entries or symbolic link in Index/")
                if entry.is_dir():
                    pending.append(entry)
                elif entry.suffix == ".iwa":
                    yield entry.relative_to(path).as_posix(), file_bytes(entry)
    elif path.suffix == ".iwa":
        yield path.name, file_bytes(path)
    elif path.is_file() and path.stat().st_size <= MAX_BYTES:
        yield from zip_members(path)
    else:
        raise ValueError("expected a regular package within the size limit")


def read(path: Path) -> Iterator[Record]:
    compressed = expanded = count = 0
    for member, data in members(path):
        compressed += len(data)
        if compressed > MAX_BYTES:
            raise ValueError("compressed IWA streams exceed size limit")
        try:
            stream = unpack(data, MAX_BYTES - expanded)
            expanded += len(stream)
            for record in records(member, stream):
                count += 1
                if count > MAX_RECORDS:
                    raise ValueError("too many IWA records")
                yield record
        except ValueError as exc:
            raise ValueError(f"{member!r}: {exc}") from exc
    if not count:
        raise ValueError("no IWA records")


def object_index(records):
    """Index the first message of each object and flag duplicate definitions."""
    result = {}
    for record in records:
        if record.index or record.identifier is None:
            continue
        number = record.identifier
        result[number] = None if number in result else record
    return result


def application(records: list[Record]) -> str | None:
    """Select the registry from the document envelope, even on a renamed ZIP."""
    choices = set()
    for r in records:
        if r.identifier != 1 or r.member.split("/")[-1] != "Document.iwa":
            continue
        if r.type_id == 10000:
            choices.add("pages")
        if r.type_id == 1:
            tags = {t.tag for t in tokens(r.payload) if t.wire == 2}
            if 2 in tags:
                choices.add("keynote")
            if tags & {1, 8}:
                choices.add("numbers")
    if len(choices) > 1:
        raise ValueError("ambiguous document registry")
    return next(iter(choices), None)
