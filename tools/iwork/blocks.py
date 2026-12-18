"""Expand a raw Snappy block when the optional native decoder is unavailable."""


def expand(data: bytes, pos: int, size: int) -> bytes:
    """Read literal and copy commands after the checked length prefix."""
    out = bytearray()
    end = len(data)
    while pos < end:
        tag = data[pos]
        pos += 1
        kind, code = tag & 3, tag >> 2
        remaining = size - len(out)
        if kind == 0:
            length = code + 1
            if code >= 60:
                width = code - 59
                if pos + width > end:
                    raise ValueError("missing Snappy literal length")
                length = 1 + int.from_bytes(data[pos : pos + width], "little")
                pos += width
            if length > remaining or pos + length > end:
                raise ValueError("Snappy literal extends past the block")
            out.extend(data[pos : pos + length])
            pos += length
            continue

        width = 1 << (kind - 1)
        if pos + width > end:
            raise ValueError("missing Snappy copy offset")
        if kind == 1:
            # The short form puts three high offset bits in the tag.
            offset = ((tag & 0xE0) << 3) | data[pos]
            length = (code & 7) + 4
        else:
            offset = int.from_bytes(data[pos : pos + width], "little")
            length = code + 1
        pos += width
        if not 0 < offset <= len(out) or length > remaining:
            raise ValueError("invalid Snappy copy span")
        start = len(out) - offset
        if offset >= length:
            out.extend(out[start : start + length])
        else:
            # An overlapping copy repeats its source as the output grows.
            seed = out[start:]
            out.extend((seed * ((length + offset - 1) // offset))[:length])
    return bytes(out)
