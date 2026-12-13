#!/usr/bin/env python3
"""Render clean Word exports and check refusals for built-in and optional TSV inputs.

The TSV needs source and ext columns. The optional permissive_code column
records the result of an earlier export without strict loss refusal.
Source paths are relative to one of
--root's directories, or the last three path components of tracked fixtures.
Requires Poppler, MuPDF tools and Pillow. A --renderer command takes an absolute input path and a PDF output path.
"""
import argparse
import csv
import filecmp
import json
import math
import subprocess
import tempfile
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path
from typing import NamedTuple
from xml.etree import ElementTree
from zipfile import ZipFile

from PIL import Image, ImageChops, ImageFilter, ImageStat


def run(*args):
    return subprocess.run(args, capture_output=True, timeout=120, check=True).stdout


def cases(manifest, roots):
    fixtures = defaultdict(list)
    for raw in run("git", "ls-files", "-z").decode().split("\0"):
        path = Path(raw)
        if path.suffix.lower() in (".rtf", ".odt", ".fodt"):
            fixtures[Path(*path.parts[-3:])].append(path)
    with manifest.open(encoding="utf-8", newline="") as file:
        for row in csv.DictReader(file, delimiter="\t"):
            name = Path(row["source"])
            target = row["ext"]
            if target not in ("doc", "docx") or name.is_absolute() or ".." in name.parts:
                raise ValueError(f"Invalid case {name} {target}")
            paths = [root / name for root in roots if (root / name).is_file()]
            if not paths:
                paths = fixtures[name]
            if len(paths) != 1:
                raise ValueError(f"Expected one source for {name}, found {paths}")
            yield paths[0].resolve(), target, row.get("permissive_code") or row.get("code")


class Page(NamedTuple):
    width: float
    height: float
    words: list


def word_boxes(data, text):
    root = ElementTree.fromstring(data)
    pages = root.findall(".//{*}page")
    if len(pages) != len(text) or not pages:
        raise ValueError("bounding box page count disagrees with extracted text")
    boxes = []
    for number, (page, content) in enumerate(zip(pages, text), 1):
        words = []
        for word in page.findall(".//{*}word"):
            x, y, right, bottom = (float(word.attrib[a]) for a in ("xMin", "yMin", "xMax", "yMax"))
            words.append((x, y, right - x, bottom - y))
        if content and not words:
            raise ValueError(f"page {number} has text but no word boxes")
        width, height = (float(page.attrib[k]) for k in ("width", "height"))
        if min(width, height) <= 0:
            raise ValueError(f"page {number} has invalid dimensions")
        boxes.append(Page(width, height, words))
    return boxes


def image_extents(data):
    # A PDF image maps the unit square through the placement matrix.
    # Its two basis vectors give the dimensions even after rotation.
    images = []
    number = 1
    stream = BytesIO(data) if isinstance(data, bytes) else data
    for _, item in ElementTree.iterparse(stream):
        tag = item.tag.rsplit("}", 1)[-1]
        if tag == "page":
            number += 1
        elif tag == "fill_image":
            a, b, c, d, x, y = map(float, item.attrib["transform"].split())
            images.append((number, math.hypot(a, b), math.hypot(c, d), x, y))
        item.clear()
    return images


def extract(pdf):
    text = run("pdftotext", "-layout", pdf, "-").decode().split("\f")
    if not text[-1]:
        text.pop()
    pages = ["".join(page.split()) for page in text]
    boxes = word_boxes(run("pdftotext", "-bbox", pdf, "-"), pages)
    # The graphics trace can be orders of magnitude larger than the PDF.
    with tempfile.TemporaryFile() as trace:
        subprocess.run(["mutool", "draw", "-q", "-F", "trace", "-o", "-", pdf],
                       stdout=trace, stderr=subprocess.PIPE, check=True, timeout=120)
        trace.seek(0)
        images = image_extents(trace)
    return pdf, pages, boxes, images


def render(source, directory, renderer):
    directory.mkdir()
    pdf = directory / (source.stem + ".pdf")
    if renderer:
        run(renderer, source, pdf)
    else:
        profile = (directory / "profile").as_uri()
        run("soffice", "-env:UserInstallation=" + profile, "--headless",
            "--convert-to", "pdf", "--outdir", directory, source)
    return extract(pdf)


def raster(pdf, number):
    page = str(number)
    data = run("pdftoppm", "-f", page, "-l", page, "-singlefile",
               "-scale-to", "1200", "-png", pdf)
    with Image.open(BytesIO(data)) as image:
        return image.convert("RGB")


def visibility(image):
    # Count colored ink as well as grayscale. A page with white text can
    # have exactly the same extracted words and positions as a visible one.
    red, green, blue = image.split()
    darkest = ImageChops.darker(ImageChops.darker(red, green), blue)
    ink = sum(darkest.histogram()[:240])
    coarse = ImageChops.invert(image.resize((128, 128), Image.Resampling.BOX))
    return ink, coarse


def word_ink(image, page, box):
    # Map corresponding words independently so subpixel positioning
    # changes do not turn into missing glyphs.
    x, y, w, h = box
    sx, sy = image.width / page.width, image.height / page.height
    rect = (max(0, math.floor(x * sx)), max(0, math.floor(y * sy)),
            min(image.width, math.ceil((x + w) * sx)), min(image.height, math.ceil((y + h) * sy)))
    if rect[0] >= rect[2] or rect[1] >= rect[3]:
        return 0, (0, 0, 0)
    ink = ImageChops.invert(image.crop(rect))
    channels = ImageStat.Stat(ink).sum
    r, g, b = ink.split()
    mass = ImageStat.Stat(ImageChops.lighter(r, ImageChops.lighter(g, b))).sum[0]
    return mass / 255, tuple(value / max(mass, 1) for value in channels)


def localized_difference(left, right, old, new):
    for index, (a, b) in enumerate(zip(old.words, new.words, strict=True)):
        count, color = word_ink(left, old, a)
        other, tint = word_ink(right, new, b)
        if max(count, other) < 2:
            continue
        if abs(count - other) > max(count, other) * 0.45:
            return f"word {index} visibility"
        if max(abs(x - y) for x, y in zip(color, tint)) > 0.18:
            return f"word {index} color"
    return None


def missing_ink(left, right):
    # Include list markers and decorations without text boxes. Look for
    # concentrated ink with no nearby counterpart on the other rendering.
    size = (max(1, left.width // 4), max(1, left.height // 4))
    def density(image):
        r, g, b = image.resize(size, Image.Resampling.BOX).split()
        return ImageChops.invert(ImageChops.darker(r, ImageChops.darker(g, b)))
    a, b = density(left), density(right)
    for ink, other in ((a, b), (b, a)):
        nearby = other.filter(ImageFilter.MaxFilter(3))
        if ImageChops.subtract(ink, nearby).getextrema()[1] > 120:
            return True
    return False


def raster_difference(left, right, old=None, new=None):
    if left.size != right.size:
        return "page dimensions"
    a, x = visibility(left)
    b, y = visibility(right)
    if abs(a - b) > 0.05 * max(a, b):
        return f"visible pixels {a} -> {b}"
    # Normalize by ink, not by page area. A single disappearing word on
    # an otherwise blank sheet must be detectable.
    mass = max(sum(ImageStat.Stat(img).sum) for img in (x, y))
    if sum(ImageStat.Stat(ImageChops.difference(x, y)).sum) > 0.12 * mass:
        return "ink position or color"
    if old is not None and new is not None:
        difference = localized_difference(left, right, old, new)
        if difference:
            return difference
    if missing_ink(left, right):
        return "localized ink visibility"
    return None


def numeric_glyphs(data):
    """Read individual amounts even when a font change splits a PDF word."""
    result = []
    pending = []

    def flush():
        if any(ch.isdecimal() for ch, *_ in pending):
            result.extend(pending)
        pending.clear()

    for line in ElementTree.fromstring(data).iter("line"):
        for node in line.iter("char"):
            value = node.attrib["c"]
            if not value.isdecimal() and value not in "+-−.,:/%‰$£€¥()":
                flush()
                continue
            quad = list(map(float, node.attrib["quad"].split()))
            if len(quad) != 8:
                raise ValueError("invalid glyph quadrilateral")
            xs, ys = quad[::2], quad[1::2]
            rect = (min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))
            pending.append((value, node.attrib["color"], node.get("alpha", "#ff"), rect))
        flush()
    return result


def numeric_difference(left, right, old, new, original, exported):
    if len(original) != len(exported):
        return "numeric glyph count"
    for i, (a, b) in enumerate(zip(original, exported)):
        if a[0] != b[0]:
            return f"numeric glyph {i} text"
        # A dot or sign can occupy fewer pixels than the antialiasing
        # noise in the surrounding word. Compare the PDF paint as well.
        if a[1:3] != b[1:3]:
            return f"numeric glyph {i} color"
        x, _ = word_ink(left, old, a[3])
        y, _ = word_ink(right, new, b[3])
        if max(x, y) >= 1 and min(x, y) < 0.25 * max(x, y):
            return f"numeric glyph {i} visibility"
    return None


def compare(before, after):
    src, text, boxes, images = before
    dst, new_text, new_boxes, new_images = after
    if text != new_text:
        return "text or pagination"
    for page, (old, new) in enumerate(zip(boxes, new_boxes, strict=True), 1):
        if abs(old.width - new.width) > 0.5 or abs(old.height - new.height) > 0.5:
            return f"page {page} dimensions"
        if len(old.words) != len(new.words):
            return f"page {page} word count"
        for index, (a, b) in enumerate(zip(old.words, new.words)):
            if any(abs(x - y) > tol for x, y, tol in zip(a, b, (1.5, 1.5, 1.5, 1.0))):
                return f"page {page} word {index} bounds {a} -> {b}"
    if len(images) != len(new_images):
        return "image count"
    for a, b in zip(images, new_images):
        if a[0] != b[0] or any(abs(x - y) > 0.5 for x, y in zip(a[1:], b[1:])):
            return f"image extent {a} -> {b}"
    for page in range(1, len(text) + 1):
        left, right = raster(src, page), raster(dst, page)
        old, new = boxes[page - 1], new_boxes[page - 1]
        difference = raster_difference(left, right, old, new)
        if not difference and any(ch.isdecimal() for ch in text[page - 1]):
            a, b = [numeric_glyphs(run("mutool", "draw", "-q", "-F", "stext",
                                       "-o", "-", path, str(page))) for path in (src, dst)]
            if not a or not b:
                raise ValueError(f"page {page} has numbers but no numeric glyphs")
            difference = numeric_difference(left, right, old, new, a, b)
        if difference:
            return f"page {page} {difference}"
    return None


def rendering_contracts(directory):
    """Core sources that must pass the initial policy."""
    plain = "Apple 123"
    longest = "W" * 32
    for control in ("", r"\pard", r"\b", r"\i", r"\qr", r"\qc"):
        for delimiter in ("", " ") if control else ("",):
            for text in (plain, longest):
                path = directory / f"body-{control[1:]}-{len(delimiter)}-{len(text)}.rtf"
                source = r"{\rtf1\ansi" + delimiter + control + " " + text + "}"
                path.write_text(source, encoding="ascii")
                yield path
    for name in ("PAGE", "NUMPAGES"):
        path = directory / f"{name}.rtf"
        path.write_text(r"{\rtf1\ansi {\field{\*\fldinst " + name + r"}{\fldrslt 1}}}",
                        encoding="ascii")
        yield path
    for text in (plain, longest):
        flat = directory / f"body-{len(text)}.fodt"
        mime = "application/vnd.oasis.opendocument.text"
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
            f'office:mimetype="{mime}" office:version="1.3">'
            f'<office:body><office:text><text:p>{text}</text:p></office:text></office:body>'
            '</office:document>'
        )
        flat.write_text(xml, encoding="ascii")
        yield flat
        packed = flat.with_suffix(".odt")
        with ZipFile(packed, "w") as package:
            package.writestr("mimetype", mime)
            package.writestr("content.xml", xml.replace("office:document", "office:document-content")
                             .replace(f' office:mimetype="{mime}"', ""))
            package.writestr("META-INF/manifest.xml", (
                '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" '
                'manifest:version="1.3">'
                f'<manifest:file-entry manifest:full-path="/" manifest:media-type="{mime}"/>'
                '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
                '</manifest:manifest>'
            ))
        yield packed


def context_cases(directory):
    """Exercise source combinations that can change visibility and layout."""
    fixtures = Path(__file__).resolve().parents[2] / "test-data/word/rendering"
    # One source has two top-level groups. A field in a tracked insertion
    # can also be rejected as unsupported content by the native reader.
    exceptions = {
        "parameters/fallback-end.rtf": "corrupt_file",
        "stories/revision-field.rtf": "unsupported_capability",
    }
    for archive in ("contexts", "combinations", "defaults"):
        with ZipFile(fixtures / f"{archive}.zip") as package:
            for name in package.namelist():
                source = Path(package.extract(name, directory / archive))
                for target in ("docx", "doc"):
                    yield source, target, exceptions.get(name, "valid")


def convert(cli, source, destination, strict=False):
    args = [cli, "--json", "convert"]
    if strict:
        args.append("--fail-on-loss")
    result = subprocess.run([*args, source, destination], capture_output=True, timeout=120)
    return result.returncode, json.loads(result.stderr if result.returncode else result.stdout)


def check(case, args):
    source, target, previous = case
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp).resolve()
        normal = root / ("normal." + target)
        strict = root / ("strict." + target)
        sentinel = b"untouched destination"
        strict.write_bytes(sentinel)
        rc, report = convert(args.cli, source, normal)
        failed, result = convert(args.cli, source, strict, strict=True)
        if failed and strict.read_bytes() != sentinel:
            raise ValueError("strict refusal replaced an existing file")
        if rc:
            if not failed or normal.exists() or previous in ("ok", "required", "valid", "readback"):
                raise ValueError(f"unexpected publication failure {report}")
            # A prior strict loss can precede a writer limit in permissive
            # mode. Only a permissive baseline establishes the latter.
            if previous == "loss":
                if not result.get("error", "").startswith("conversion refused a loss"):
                    raise ValueError(f"expected loss refusal, received {result}")
            elif previous and report.get("code") != previous:
                raise ValueError(f"input error changed from {previous} to {report}")
            if report.get("code") not in {
                "limit_exceeded", "unsupported_capability", "unsupported_format",
                "corrupt_file", "document_protected",
            }:
                raise ValueError(f"unexpected input error {report}")
            return report["code"]
        if report["findings_retained"] + report["findings_omitted"]:
            if previous in ("required", "readback"):
                raise ValueError(f"verified context refused {result}")
            if not failed or not result.get("error", "").startswith("conversion refused a loss"):
                raise ValueError(f"expected loss refusal, received {result}")
            if previous == "refuse":
                # Exercise both renderings too. Equal visible pages can
                # coexist with a real metadata or editing loss.
                compare(render(source, root / "source", args.renderer),
                        render(normal, root / "target", args.renderer))
            return "loss"
        if previous == "refuse":
            raise ValueError("unverified context passed strict export")
        if failed:
            message = result.get("error", "")
            if (previous != "required"
                    and message.startswith("conversion refused a loss:")
                    and message.endswith(": OutputNotEquivalent")):
                return "readback"
            raise ValueError(f"unexpected strict failure {result}")
        if previous == "readback":
            raise ValueError("unresolved defaults passed strict export")
        if not filecmp.cmp(strict, normal, shallow=False):
            raise ValueError("clean exports differ or strict mode failed")
        difference = compare(render(source, root / "source", args.renderer),
                             render(strict, root / "target", args.renderer))
        if difference:
            raise ValueError(difference)
        return "rendered"


def main():
    if __package__:
        from .word_contexts import contexts as paired_cases
    else:
        from word_contexts import contexts as paired_cases

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path, nargs="*")
    parser.add_argument("--root", action="append", type=Path, default=[])
    parser.add_argument("--cli", default="litchi")
    parser.add_argument("--renderer")
    parser.add_argument("-j", type=int, default=1)
    args = parser.parse_args()

    def attempt(case):
        try:
            return check(case, args)
        except (ValueError, KeyError, OSError, ElementTree.ParseError, subprocess.SubprocessError) as exc:
            print(case[0], case[1], exc, flush=True)
            return "failed"

    inputs = [case for path in args.manifest for case in cases(path, args.root)]
    with tempfile.TemporaryDirectory() as tmp, ThreadPoolExecutor(max_workers=args.j) as workers:
        core = []
        for path in rendering_contracts(Path(tmp).resolve()):
            for target in ("docx", "doc"):
                # Implicit ODT widow control differs. A DOCX paragraph mark
                # loses active bold or italic at the end of these RTF runs.
                mark = target == "docx" and path.stem.startswith(("body-b-", "body-i-"))
                expected = "readback" if path.suffix != ".rtf" or mark else "required"
                core.append((path, target, expected))
        verified = Counter(workers.map(attempt, core))
        print("Rendering contracts", dict(verified), flush=True)
        paired = Counter(workers.map(attempt, paired_cases(Path(tmp).resolve())))
        print("Paired contexts", dict(paired), flush=True)
        contexts = Counter(workers.map(attempt, context_cases(Path(tmp).resolve())))
        print("Source contexts", dict(contexts), flush=True)
        totals = Counter(workers.map(attempt, inputs))
    print(dict(totals))
    return int(not verified["rendered"] or verified["failed"] or paired["failed"] or contexts["failed"] or totals["failed"])


if __name__ == "__main__":
    raise SystemExit(main())
