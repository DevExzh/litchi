"""Native PDF comparison for the strict ODF export oracle.

Use Poppler's word boxes for text and its SVG output to inspect the ink of
individual glyphs in clipped cell runs. A word box can extend beyond the
printed cell even when its last glyph has been cut in half.
"""

import hashlib
import os
import subprocess
from xml.etree import ElementTree

from fontTools.pens.boundsPen import BoundsPen
from fontTools.svgLib.path import parse_path

TOLERANCE_PT = 0.05
RESOLUTIONS = (90, 200)


def words(path):
    output = subprocess.check_output(
        ["pdftotext", "-bbox-layout", "-enc", "UTF-8", path, "-"], timeout=120)
    doc = ElementTree.fromstring(output)
    return [[[word.text or "", *(float(word.get(k)) for k in ("xMin", "yMin", "xMax", "yMax"))]
             for word in page.iterfind(".//{*}word")] for page in doc.iterfind(".//{*}page")]


def rasters(path, resolution, count):
    """Hash the PPM stream in chunks, including very large printed pages."""
    with subprocess.Popen(["pdftoppm", "-r", str(resolution), path],
                          stdout=subprocess.PIPE) as proc:
        try:
            for _ in range(count):
                stream = proc.stdout
                headers = [stream.readline() for _ in range(3)]
                if headers[0] != b"P6\n" or headers[2] != b"255\n":
                    raise ValueError(f"Invalid Poppler raster header {headers}")
                width, height = map(int, headers[1].split())
                remaining = width * height * 3
                digest = hashlib.sha256(b"".join(headers))
                while remaining:
                    block = stream.read(min(remaining, 1 << 20))
                    if not block:
                        raise ValueError("Truncated Poppler raster")
                    digest.update(block)
                    remaining -= len(block)
                yield digest.hexdigest()
            if stream.read(1) or proc.wait(timeout=120):
                raise ValueError("Unexpected Poppler raster page count or exit status")
        finally:
            if proc.poll() is None:
                proc.kill()


def _bounds(node):
    pen = BoundsPen(None)
    for path in node.iterfind(".//{*}path"):
        parse_path(path.get("d", ""), pen)
    return pen.bounds


def clipped_ink(path, page):
    """Compare glyph clipping in paint order, including merged-cell labels.

    Cairo encloses the glyphs of a clipped cell in a clip group. Intersect
    the actual curved glyph bounds with each ancestor's clipping rectangle.
    Store the run position, glyph ordinal and cut on each side. A wholly
    missing glyph is also covered by the word and raster comparisons.
    """
    svg = subprocess.check_output(["pdftocairo", "-svg", "-f", str(page), "-l",
                                   str(page), path, "-"], timeout=120)
    doc = ElementTree.fromstring(svg)
    ids = {n.get("id"): n for n in doc.iter() if n.get("id")}
    outlines = {}
    result = []
    index = 0

    def visit(node, clips):
        nonlocal index
        if node.tag.endswith("}defs"):
            return
        if ref := node.get("clip-path"):
            clip = ids[ref.removeprefix("url(#").removesuffix(")")]
            box = _bounds(clip)
            if box:
                clips = (*clips, box)
        glyph = node.get("{http://www.w3.org/1999/xlink}href", "").removeprefix("#")
        if node.tag.endswith("}use") and glyph.startswith("glyph"):
            index += 1
            if clips:
                if glyph not in outlines:
                    outlines[glyph] = _bounds(ids[glyph])
                ink = outlines[glyph]
                if ink:
                    x, y = float(node.get("x", 0)), float(node.get("y", 0))
                    cuts = [max(0.0, max(c[0] for c in clips) - x - ink[0]),
                            max(0.0, max(c[1] for c in clips) - y - ink[1]),
                            max(0.0, x + ink[2] - min(c[2] for c in clips)),
                            max(0.0, y + ink[3] - min(c[3] for c in clips))]
                    if max(cuts) > 0.001:
                        result.append([index, x, y, *cuts])
        for item in node:
            visit(item, clips)

    visit(doc, ())
    return result


def pages(path, spreadsheet):
    summary = subprocess.check_output(["pdfinfo", path], text=True, timeout=120,
                                      env={**os.environ, "LC_ALL": "C"})
    count = int(next(line.split()[1] for line in summary.splitlines()
                     if line.startswith("Pages:")))
    boxes = words(path)
    if count <= 0 or len(boxes) != count:
        raise ValueError("Unexpected PDF page count")
    results = [dict(words=page, clipped=clipped_ink(path, i) if spreadsheet else [])
               for i, page in enumerate(boxes, 1)]
    for dpi in RESOLUTIONS:
        for page, digest in zip(results, rasters(path, dpi, count), strict=True):
            page[str(dpi)] = digest
    return results
