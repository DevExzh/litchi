#!/usr/bin/env python3
"""Render clean Word exports and check refusals for built-in and optional TSV inputs.

The TSV needs source and ext columns. The optional permissive_code column
records the result of an earlier export without strict loss refusal.
Source paths are relative to one of
--root's directories, or the last three path components of tracked fixtures.
Requires Poppler, MuPDF tools, Pillow and the en_US.UTF-8, C.UTF-8 and
zh_TW.UTF-8 locales. A
--renderer command takes an absolute input path and a PDF output path
and must honor LC_ALL and use a fresh profile in the output directory.
"""
import argparse
import csv
import filecmp
import json
import math
import os
import subprocess
import tempfile
from bisect import bisect_left
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path
from typing import NamedTuple
from xml.etree import ElementTree
from zipfile import ZipFile

from PIL import Image, ImageChops, ImageFilter, ImageStat


def run(*args, env=None):
    return subprocess.run(args, env=env, capture_output=True, timeout=120, check=True).stdout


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
    strokes: tuple = ()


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


def image_extents(data, boxes=None):
    """Stream placed images and attach horizontal strokes to their pages."""
    # A PDF image maps the unit square through the placement matrix.
    # Its two basis vectors give the dimensions even after rotation.
    images = []
    number = 1
    stream = BytesIO(data) if isinstance(data, bytes) else data
    segments = []
    matrix = previous = None
    for event, item in ElementTree.iterparse(stream, events=("start", "end")):
        tag = item.tag.rsplit("}", 1)[-1]
        if event == "start":
            if tag == "stroke_path":
                matrix = tuple(map(float, item.attrib["transform"].split()))
                previous = None
            continue
        if tag == "page":
            if boxes is not None:
                if number > len(boxes):
                    raise ValueError("trace has extra pages")
                boxes[number - 1] = boxes[number - 1]._replace(strokes=tuple(sorted(segments)))
            segments.clear()
            number += 1
        elif tag == "stroke_path":
            matrix = previous = None
        elif matrix and tag in ("moveto", "lineto"):
            # MuPDF reports local path coordinates. Transform before
            # testing whether an underline or strike crosses a word.
            a, b, c, d, x, y = matrix
            u, v = float(item.attrib["x"]), float(item.attrib["y"])
            point = a * u + c * v + x, b * u + d * v + y
            if tag == "lineto" and previous and abs(previous[1] - point[1]) < 0.05:
                left, right = sorted((previous[0], point[0]))
                if right > left:
                    segments.append((point[1], left, right))
            previous = point
        elif tag == "fill_image":
            a, b, c, d, x, y = map(float, item.attrib["transform"].split())
            images.append((number, math.hypot(a, b), math.hypot(c, d), x, y))
        item.clear()
    if boxes is not None and number - 1 != len(boxes):
        raise ValueError("trace page count disagrees with extracted text")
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
        images = image_extents(trace, boxes)
    return pdf, pages, boxes, images


LOCALES = ("en_US.UTF-8", "C.UTF-8", "zh_TW.UTF-8")


def locale_environment(locale):
    # Set the subprocess environment, leaving parallel workers independent.
    return dict(os.environ, LANG=locale, LC_ALL=locale, LANGUAGE=locale.split(".")[0],
                SAL_USE_VCLPLUGIN="svp")


def render(source, directory, renderer, locale=LOCALES[0]):
    directory.mkdir()
    pdf = directory / (source.stem + ".pdf")
    env = locale_environment(locale)
    if renderer:
        run(renderer, source, pdf, env=env)
    else:
        profile = (directory / "profile").as_uri()
        run("soffice", "-env:UserInstallation=" + profile, "--headless",
            "--convert-to", "pdf", "--outdir", directory, source, env=env)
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


def word_lines(page, word):
    x, y, width, height = word
    index = bisect_left(page.strokes, (y,))
    lines = []
    while index < len(page.strokes):
        position, left, right = page.strokes[index]
        if position > y + height + 1:
            break
        if min(right, x + width) - max(left, x) > 0.5:
            lines.append((position, left, right))
        index += 1
    return lines


def glyph_styles(data):
    """Compare faces and ink bounds even when the advances are identical."""
    result = []
    for font in data.iter("font"):
        for node in font.iter("char"):
            if node.attrib["c"].isspace():
                continue
            quad = list(map(float, node.attrib["quad"].split()))
            if len(quad) != 8:
                raise ValueError("invalid glyph quadrilateral")
            x, y = quad[::2], quad[1::2]
            result.append((node.attrib["c"], font.attrib["name"], float(font.attrib["size"]),
                           max(x) - min(x), max(y) - min(y)))
    return result


def style_difference(a, b):
    before, after = glyph_styles(a), glyph_styles(b)
    if not before or not after:
        raise ValueError("page has words but no styled glyphs")
    if len(before) != len(after):
        return "styled glyph count"
    for i, (x, y) in enumerate(zip(before, after)):
        if x[:2] != y[:2] or abs(x[2] - y[2]) > 0.05:
            return f"glyph {i} face or size"
        if any(abs(u - v) > 0.5 for u, v in zip(x[3:], y[3:])):
            return f"glyph {i} ink bounds"
    return None


def numeric_glyphs(data):
    """Read individual amounts even when a font change splits a PDF word."""
    result = []
    pending = []

    def flush():
        if any(ch.isdecimal() for ch, *_ in pending):
            result.extend(pending)
        pending.clear()

    root = data if isinstance(data, ElementTree.Element) else ElementTree.fromstring(data)
    for line in root.iter("line"):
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
            first, second = word_lines(old, a), word_lines(new, b)
            if len(first) != len(second) or any(
                    abs(x - y) > tol for left, right in zip(first, second)
                    for x, y, tol in zip(left, right, (0.5, 1.5, 1.5))):
                return f"page {page} word {index} line decoration"
    if len(images) != len(new_images):
        return "image count"
    for a, b in zip(images, new_images):
        if a[0] != b[0] or any(abs(x - y) > 0.5 for x, y in zip(a[1:], b[1:])):
            return f"image extent {a} -> {b}"
    for page in range(1, len(text) + 1):
        left, right = raster(src, page), raster(dst, page)
        old, new = boxes[page - 1], new_boxes[page - 1]
        difference = raster_difference(left, right, old, new)
        if not difference and text[page - 1]:
            original, exported = [ElementTree.fromstring(run(
                "mutool", "draw", "-q", "-F", "stext", "-o", "-", path, str(page)
            )) for path in (src, dst)]
            if any(ch.isdecimal() for ch in text[page - 1]):
                a, b = numeric_glyphs(original), numeric_glyphs(exported)
                if not a or not b:
                    raise ValueError(f"page {page} has numbers but no numeric glyphs")
                difference = numeric_difference(left, right, old, new, a, b)
            if not difference:
                difference = style_difference(original, exported)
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
    for archive in ("contexts", "combinations", "defaults", "application", "odt-values", "imports"):
        with ZipFile(fixtures / f"{archive}.zip") as package:
            for name in package.namelist():
                source = Path(package.extract(name, directory / archive))
                for target in ("docx", "doc"):
                    expected = exceptions.get(name, "valid")
                    if archive == "application":
                        expected = application_expectation(name, target)
                    elif archive in ("odt-values", "imports"):
                        expected = import_expectation(name)
                    yield source, target, expected


def import_expectation(name):
    folder, file = name.split("/")
    if folder == "rtf-values" and file in {"cp-08.rtf", "cp-09.rtf"}:
        return "unsupported_capability"
    # Malformed XML, invalid RTF parameters and duplicate font numbers
    # stop in the native reader before the strict checks run.
    if ((folder == "odt-values" and file.startswith(("dup-attr-ns", "dup-color-ns")))
            or (folder == "rtf-values" and file in {
                "cp-06.rtf", "deff-07.rtf", "deff-08.rtf", "deff-09.rtf", "dl-05.rtf",
                "fs-p04.rtf", "fs-p13.rtf", "fs-p14.rtf", "fs-p15.rtf",
                "fs-s04.rtf", "fs-s13.rtf", "fs-s14.rtf", "fs-s15.rtf",
                "lg-05.rtf", "pg-gut-neg.rtf", "rv-02.rtf", "u-03.rtf", "u-04.rtf",
            }) or name == "rtf-stories/r-tbl-fewer-cellx.rtf"
            or (folder == "font-tables" and file in {"dup-num.rtf", "dup-num2.rtf", "dup-zero.rtf"})):
        return "corrupt_file"
    if file.startswith("dd-style-text-family-first"):
        return "required"
    if file.startswith("dd-style-") or file in {"dup-style-name.fodt", "dup-style-name-pkg.odt"}:
        return "DuplicateStyleName"
    if file in {"ct-nosemi.rtf", "nosemi-space.rtf", "nosemi-2nd.rtf"}:
        return "UnterminatedColorEntry"
    if folder in {"page-area", "import-checks"} and file.startswith(("nw-", "nh-")):
        if file in {"nw-72pt.fodt", "nw-100pt.fodt", "nw-144pt.fodt"}:
            return "required"
        return "InsufficientTextArea"
    return "valid"


def application_expectation(name, target):
    if name.startswith(("lengths/mg-short-negzero", "lengths/mg-sides-negzero",
                        "lengths/st-two-pp-", "lengths/st-two-tp-")):
        return "refuse"
    if (name.startswith("numeric-layout/") or
            (name.startswith(("lengths/", "signed-lengths/")) and "-plus" in name)):
        return "refuse"
    if name.startswith("layout-and-script/margin-shorthand-"):
        return "ImplicitPageMargins"
    if (name.startswith("layout-and-script/w-")
            or (name.startswith("symbol-paragraphs/") and not name.endswith("/w-mixed-sep.fodt"))
            or name.startswith("rtf-script/rw-")
            or name in {"rtf-script/r-punct.rtf", "rtf-script/r-sym.rtf"}):
        return "ImplicitLanguage"
    if (name.startswith(("font-examples/", "run-examples/"))
            and name.endswith(("/r-fs0.rtf", "/r-jp-fs0.rtf"))):
        return "corrupt_file"
    if name in {"body-layout/master-not-standard.fodt", "body-layout/master-not-standard-pkg.odt"}:
        return "ImplicitPageSize"
    if name == "body-layout/implicit-margins.fodt":
        return "ImplicitPageMargins"
    if name == "body-layout/he-il-explicit-page-direction.fodt":
        return "ImplicitFontFamily"
    if name in {"body-layout/trailing-space-right.fodt", "body-layout/trailing-space-center.fodt"}:
        return "readback"
    if name in {"application-defaults/locale-plain.fodt", "application-defaults/locale-widows2.fodt",
                "application-defaults/flat-kerning-control.fodt"}:
        return "ImplicitPageSize"
    if name == "application-defaults/packaged-kerning.odt":
        return "ImplicitKerning"
    if name == "application-defaults/japanese-implicit-size.rtf" and target == "docx":
        return "ImplicitEastAsianSize"
    if name == "application-defaults/japanese-explicit-size-control.rtf" and target == "docx":
        return "ImplicitLanguage"
    return "valid"


def verify_render_locales(directory, renderer):
    # The strict converter must refuse this source. Outside conversion,
    # its implicit paper is a control for wrappers that ignore LC_ALL.
    source = directory / "application" / "application-defaults" / "locale-plain.fodt"
    sizes = []
    for locale in LOCALES:
        _, _, pages, _ = render(source, directory / f"paper-{locale}", renderer, locale)
        sizes.append((round(pages[0].width), round(pages[0].height)))
    if sizes != [(612, 792), (595, 842), (595, 842)]:
        raise ValueError(f"expected Letter and A4 from the renderer, got {sizes}")
    print(f"Implicit paper control {dict(zip(LOCALES, sizes))}", flush=True)

    # C and zh_TW use the same paper. Verify that an isolated neutral
    # character actually selects a different script in the CJK profile.
    source = directory / "application" / "layout-and-script" / "w-euro.fodt"
    styles = {}
    for locale in LOCALES:
        pdf, *_ = render(source, directory / f"script-{locale}", renderer, locale)
        trace = ElementTree.fromstring(run("mutool", "draw", "-q", "-F", "stext", "-o", "-", pdf))
        styles[locale] = [(font.attrib["name"], float(font.attrib["size"]))
                          for font in trace.iter("font")
                          if any(c.get("c") == "€" for c in font.iter("char"))]
    if not all(styles.values()) or styles["C.UTF-8"] == styles["zh_TW.UTF-8"]:
        raise ValueError(f"renderer did not distinguish C and CJK script defaults {styles}")
    print(f"Implicit script control {styles}", flush=True)


def seed_checks(directory, renderer, locale):
    """Independently render paired sources, including unchanged controls."""
    differences = identical = 0
    for family in ("glyphs", "emphasis", "word-ink"):
        folder = directory / "application" / family

        def draw(path):
            return render(path, folder / f"{path.stem}-{locale}", renderer, locale)

        base = draw(folder / "base.rtf")
        for path in sorted(folder.glob("*.rtf")):
            if path.stem.startswith("id"):
                if path.stem.endswith("a"):
                    other = path.with_name(path.stem[:-1] + "b.rtf")
                    if compare(draw(path), draw(other)):
                        raise ValueError(f"identical renders differ for {path.name}")
                    identical += 1
            elif path.stem != "base":
                if not compare(base, draw(path)):
                    raise ValueError(f"missed rendering difference for {path.name}")
                differences += 1
    if (differences, identical) != (60, 20):
        raise ValueError("missing paired visibility inputs")
    print(f"{locale} detected {differences} visual differences, {identical} identical controls", flush=True)


STRICT_REASONS = {
    "ImplicitPageSize", "ImplicitWritingDirection", "ImplicitKerning",
    "ImplicitEastAsianSize", "ImplicitPageMargins", "ImplicitFontFamily",
    "ImplicitFontSize", "ImplicitLanguage", "ImplicitParagraphAlignment",
    "DuplicateStyleName", "UnterminatedColorEntry", "InsufficientTextArea",
}


def convert(cli, source, destination, strict=False, locale=LOCALES[0]):
    args = [cli, "--json", "convert"]
    if strict:
        args.append("--fail-on-loss")
    result = subprocess.run([*args, source, destination], capture_output=True, timeout=120,
                            env=locale_environment(locale))
    return result.returncode, json.loads(result.stderr if result.returncode else result.stdout)


def check(case, args, locale=LOCALES[0]):
    source, target, previous = case
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp).resolve()
        normal = root / ("normal." + target)
        strict = root / ("strict." + target)
        sentinel = b"untouched destination"
        strict.write_bytes(sentinel)
        rc, report = convert(args.cli, source, normal, locale=locale)
        failed, result = convert(args.cli, source, strict, strict=True, locale=locale)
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
            if previous in ("required", "readback") or previous in STRICT_REASONS:
                raise ValueError(f"verified context refused {result}")
            if not failed or not result.get("error", "").startswith("conversion refused a loss"):
                raise ValueError(f"expected loss refusal, received {result}")
            if previous == "refuse":
                # Exercise both renderings too. Equal visible pages can
                # coexist with a real metadata or editing loss.
                compare(render(source, root / "source", args.renderer, locale),
                        render(normal, root / "target", args.renderer, locale))
            return "loss"
        if previous == "refuse":
            raise ValueError("unverified context passed strict export")
        if failed:
            message = result.get("error", "")
            if message.startswith("conversion refused a loss:"):
                reason = message.rsplit(": ", 1)[-1]
                if previous in STRICT_REASONS:
                    if reason == previous:
                        return reason
                elif previous != "required":
                    if reason in STRICT_REASONS and previous != "readback":
                        return reason
                    if reason == "OutputNotEquivalent":
                        return "readback"
            raise ValueError(f"unexpected strict failure {result}")
        if previous == "readback" or previous in STRICT_REASONS:
            raise ValueError("unverified source passed strict export")
        if not filecmp.cmp(strict, normal, shallow=False):
            raise ValueError("clean exports differ or strict mode failed")
        difference = compare(render(source, root / "source", args.renderer, locale),
                             render(strict, root / "target", args.renderer, locale))
        if difference:
            raise ValueError(difference)
        return "rendered"


def check_locales(case, args):
    decisions = [check(case, args, locale) for locale in LOCALES]
    if len(set(decisions)) != 1:
        raise ValueError(f"locale decisions differ {dict(zip(LOCALES, decisions))}")
    return decisions[0]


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
            return check_locales(case, args)
        except (ValueError, KeyError, OSError, ElementTree.ParseError, subprocess.SubprocessError) as exc:
            print(case[0], case[1], exc, flush=True)
            return "failed"

    inputs = [case for path in args.manifest for case in cases(path, args.root)]
    with tempfile.TemporaryDirectory() as tmp, ThreadPoolExecutor(max_workers=args.j) as workers:
        core = []
        for path in rendering_contracts(Path(tmp).resolve()):
            for target in ("docx", "doc"):
                # DOCX drops the active mark in these two RTF contexts.
                mark = target == "docx" and path.stem.startswith(("body-b-", "body-i-"))
                expected = {".fodt": "ImplicitPageSize", ".odt": "ImplicitKerning"}.get(
                    path.suffix, "readback" if mark else "required")
                if path.stem in {"PAGE", "NUMPAGES"}:
                    expected = "ImplicitLanguage"
                core.append((path, target, expected))
        verified = Counter(workers.map(attempt, core))
        print("Rendering contracts", dict(verified), flush=True)
        paired = Counter(workers.map(attempt, paired_cases(Path(tmp).resolve())))
        print("Paired contexts", dict(paired), flush=True)
        contexts = Counter(workers.map(attempt, context_cases(Path(tmp).resolve())))
        print("Source contexts", dict(contexts), flush=True)
        verify_render_locales(Path(tmp).resolve(), args.renderer)
        for locale in LOCALES:
            seed_checks(Path(tmp).resolve(), args.renderer, locale)
        totals = Counter(workers.map(attempt, inputs))
    print(dict(totals))
    return int(not verified["rendered"] or verified["failed"] or paired["failed"] or contexts["failed"] or totals["failed"])


if __name__ == "__main__":
    raise SystemExit(main())
