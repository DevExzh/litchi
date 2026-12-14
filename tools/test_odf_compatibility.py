"""Compare ordinary conversion to freshly generated reference packages.

Supply --baseline and --cli pointing to two independent litchi builds with
the same features. Enable litchi-convert/ods and litchi-convert/odp in both.
Use PyUNO and --office pointing to LibreOffice's program folder. The three
UTF-8 locales must be available to Python through the system or LOCPATH.
Printed comparisons require Poppler's pdfinfo, pdftotext and pdftohtml.
By default the test enumerates the tracked sheet and slide corpus. Additional
files and directories are accepted. --pairs adds a JSON list of [path, target]
pairs, for example when testing a private corpus or generated cases.

Both verification settings are tested on strict ODF routes. Every successful
strict spreadsheet export must also pass the reference strict path and retain
cell values, errors, displayed strings, font families and sizes, backgrounds,
page count and per-page printed text in three separate Calc processes.
"""

import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
import filecmp
import hashlib
import json
import locale
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

if __package__:
    from . import odf_render_samples as ods
    from .test_strict_odf_conversion import open_office
else:
    import odf_render_samples as ods
    from test_strict_odf_conversion import open_office


FAMILIES = (("xls", "xlsb", "xlsx", "ods"), ("ppt", "pptx", "odp"))
LOCALES = ("en_US", "de_DE", "zh_TW")
SEED = b"existing destination"


def value_controls(work):
    """Typed ODS operands must not be converted as text or blank values."""
    for kind, attribute in [
        ("float", 'office:value=" 3.50 "'),
        ("percentage", 'office:value=" 0.125 "'),
        ("currency", 'office:value=" 3.50 " office:currency="USD"'),
        ("date", 'office:date-value="2024-02-29T04:05:06+01:00"'),
        ("date", 'office:date-value="2024-02-29T24:00:00"'),
        ("time", 'office:time-value=" PT1H"'),
    ]:
        cell = f'<table:table-cell office:value-type="{kind}" {attribute}/>'
        dependent = ods.row(ods.formula("SUM([.A1];1)", "1"))
        body = f'<table:table table:name="S">{ods.row(cell)}{dependent}</table:table>'
        path = work / (hashlib.sha256(body.encode()).hexdigest() + ".ods")
        ods.package(path, body)
        for target in ("xls", "xlsx", "xlsb"):
            yield path, target


def cases(extra, manifest, tracked):
    root = Path(__file__).resolve().parents[1]
    files = []
    if tracked:
        listing = subprocess.check_output(["git", "ls-files", "-z", "test-data"], cwd=root)
        files.extend(root / os.fsdecode(path) for path in listing.split(b"\0") if path)
    for path in extra:
        files.extend(sorted(path.iterdir()) if path.is_dir() else [path])
    for source in files:
        ext = source.suffix[1:].lower()
        for family in FAMILIES:
            if ext in family:
                for target in family:
                    if target != ext:
                        yield source.resolve(), target
    if manifest:
        for path, target in json.loads(manifest.read_text()):
            # Explicit manifests can include different paths to the same file.
            yield Path(path).absolute(), target


def convert(cli, source, output, *options):
    output.write_bytes(SEED)
    call = subprocess.run([cli, "convert", *options, source, output], timeout=120,
                          text=True, errors="replace", capture_output=True)
    if call.returncode == 0:
        assert output.stat().st_size > len(SEED), (source, output)
        return None
    assert output.read_bytes() == SEED, (source, options, call.stderr)
    code = re.search(r"error\[([a-z_]+)\]", call.stderr)
    assert call.returncode > 0 and code, (source, output, call.returncode, call.stderr[:300])
    if "--fail-on-loss" in options and "conversion refused a loss:" in call.stderr:
        return call.returncode, code[1], call.stderr.split("conversion refused a loss:", 1)[1].strip()
    return call.returncode, code[1]


def golden_count(source, target):
    # PowerPoint can enumerate multiple comment parts in either order.
    # Capture the complete packages the reference actually writes. Never
    # reorder, unzip or normalize a candidate to make it match.
    if target == "ppt" and source.suffix.lower() == ".pptx":
        try:
            with ZipFile(source) as book:
                if sum(name.startswith("ppt/comments/") for name in book.namelist()) > 1:
                    return 24
        except BadZipFile:
            pass  # Compare the actual reader errors as for any other input.
    return 1


def check(baseline, cli, work, index, case, inspect_ordinary=False):
    source, target = case
    assert source.is_file(), source
    assert target in FAMILIES[0] + FAMILIES[1] + ("doc", "docx"), target
    folder = work / str(index)
    folder.mkdir()
    goldens = []
    for n in range(golden_count(source, target)):
        reference = folder / f"reference-{n}.{target}"
        status = convert(baseline, source, reference)
        if n == 0:
            expected = status
        assert status == expected, (source, target, expected, status)
        if any(filecmp.cmp(path, reference, shallow=False) for path in goldens):
            reference.unlink()
        else:
            goldens.append(reference)

    result = folder / f"candidate.{target}"
    actual = convert(cli, source, result)
    assert expected == actual, (source, target, expected, actual)
    assert any(filecmp.cmp(ref, result, shallow=False) for ref in goldens), (source, target)
    counts = Counter(requests=1, ordinary=int(not actual), rejected=int(bool(actual)),
                     variants=int(len(goldens) > 1))
    for path in goldens:
        path.unlink()

    publish = False
    if source.suffix.lower() in (".ods", ".odp", ".fods", ".fodp") or target in ("ods", "odp"):
        outputs = [folder / f"strict-{i}.{target}" for i in range(2)]
        outcomes = []
        for strict, flags in zip(outputs, [(), ("--no-verify-output",)], strict=True):
            reference = convert(baseline, source, strict, "--fail-on-loss", *flags)
            rejection = convert(cli, source, strict, "--fail-on-loss", *flags)
            outcomes.append(rejection)
            if target == "ods" and reference:
                assert rejection == reference, (source, target, flags, reference, rejection)
            if rejection:
                assert actual or reference or rejection[0] == 5, (source, target, rejection)
            else:
                assert not reference and not actual and target == "ods", (source, target)
                publish = True
        assert outcomes[0] == outcomes[1], (source, target, outcomes)
        counts["strict" if publish else "refused"] += 1
        if publish:
            assert filecmp.cmp(*outputs, shallow=False), (source, target, "verification")
        else:
            outputs[0].unlink()
        outputs[1].unlink()

    render = target == "ods" and not actual and (publish or inspect_ordinary)
    record = dict(source=str(source), target=target, counts=counts, refusal=actual)
    if not actual:
        with result.open("rb") as stream:
            record["sha256"] = hashlib.file_digest(stream, "sha256").hexdigest()
    if render:
        if publish:
            result.unlink()
            result = outputs[0]
        return record, [str(source), str(result), publish]
    result.unlink()
    folder.rmdir()
    return record, None


def start_calc(office, profile, language):
    locale.setlocale(locale.LC_ALL, language + ".UTF-8")
    tag = language.replace("_", "-")
    user = profile / "user"
    user.mkdir(parents=True)
    (user / "registrymodifications.xcu").write_text(
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry">'
        '<item oor:path="/org.openoffice.Setup/L10N">'
        '<prop oor:name="ooSetupSystemLocale" oor:op="fuse">'
        f'<value>{tag}</value></prop></item></oor:items>')
    desktop, options, prop, formatter, uno = open_office(office, profile)
    context = uno.getComponentContext()
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context)
    settings = provider.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationUpdateAccess",
        (prop("nodepath", "/org.openoffice.Setup/L10N"),))
    settings.setPropertyValue("ooSetupSystemLocale", tag)
    settings.commitChanges()
    assert settings.getPropertyValue("ooSetupSystemLocale") == tag, language
    return desktop, options, formatter, prop


def printed_cells(doc, prop, pdf):
    """Keep the page boundaries, including empty pages and clipped numbers."""
    # Use the imported page style unchanged. Calc supplies a sheet name
    # and page numbers when an ODS omits its default master page.
    try:
        doc.storeToURL(pdf.as_uri(), (prop("FilterName", "calc_pdf_Export"),
                                     prop("Overwrite", True)))
        info = subprocess.check_output(["pdfinfo", pdf], timeout=30,
                                       env=dict(os.environ, LC_ALL="C"))
        count = int(re.search(rb"(?m)^Pages:\s+(\d+)", info)[1])
        text = subprocess.check_output(
            ["pdftotext", "-enc", "UTF-8", "-layout", pdf, "-"], timeout=30)
        pages = text.decode("utf-8").split("\f")
        if pages[-1] == "":
            pages.pop()
        assert len(pages) == count, (pdf, count, len(pages))
        # UNO reports the logical cell font. Also compare the actual font
        # chosen by the renderer, ignoring PDF font subset identifiers and
        # run boundaries. Zoom scales Poppler's integer size measurements.
        xml = subprocess.check_output(
            ["pdftohtml", "-q", "-xml", "-i", "-nomerge", "-fontfullname",
             "-zoom", "3", "-stdout", pdf], timeout=30)
        rendered = ElementTree.fromstring(xml)
        fonts = {f.attrib["id"]: (re.sub(r"^[A-Z]{6}\+", "", f.attrib["family"]), f.attrib["size"])
                 for f in rendered.iter("fontspec")}
        result = []
        for text, page in zip(pages, rendered.findall("page"), strict=True):
            glyphs = [(char, fonts[run.attrib["font"]]) for run in page.iter("text")
                      for char in "".join(run.itertext()) if not char.isspace()]
            assert glyphs or not text.strip(), (pdf, "missing printed font information")
            result.append((text.split(), glyphs))
        return result
    finally:
        pdf.unlink(missing_ok=True)


def cell_display(calc, path, language, pdf):
    desktop, options, formatter, prop = calc
    doc = desktop.loadComponentFromURL(Path(path).as_uri(), "_blank", 0, options)
    assert doc, path
    try:
        doc.calculateAll()
        formatter.attachNumberFormatsSupplier(doc)
        decimal = "," if language == "de_DE" else "."
        assert decimal in formatter.convertNumberToString(0, 1.5), language
        result, backgrounds = {}, {}
        for sheet in doc.Sheets:
            cells = {}
            for area in sheet.queryContentCells(1 | 2 | 4 | 16).getRangeAddresses():
                for row in range(area.StartRow, area.EndRow + 1):
                    for column in range(area.StartColumn, area.EndColumn + 1):
                        cell = sheet.getCellByPosition(column, row)
                        value = (cell.String, cell.Value, cell.Error)
                        if pdf:
                            value += (cell.CharFontName, cell.CharHeight)
                        cells[row, column] = value
            result[sheet.Name] = cells
            if pdf:
                # Include the blank space within the admitted table. A fill
                # can come from a row, column or named parent style.
                addresses = set(cells) | {(y, x) for y in range(16) for x in range(3)}
                for row, column in addresses:
                    cell = sheet.getCellByPosition(column, row)
                    backgrounds[sheet.Name, row, column] = cell.CellBackColor
        printed = printed_cells(doc, prop, pdf) if pdf else None
        return result, printed, backgrounds
    finally:
        doc.close(True)


def display_batch(office, manifest, language):
    calc = start_calc(office, manifest.parent / "profile", language)
    counts = Counter()
    for source, output, strict in json.loads(manifest.read_text()):
        pdf = manifest.parent / "print.pdf" if strict else None
        original, before, fills = cell_display(calc, source, language, pdf)
        converted, after, exported_fills = cell_display(calc, output, language, pdf)
        if strict:
            assert list(original) == list(converted), (source, language, list(original), list(converted))
            assert len(before) == len(after), (source, language, "page count", len(before), len(after))
            for page, (left, right) in enumerate(zip(before, after, strict=True), 1):
                assert left == right, (source, language, "printed cells", page, left, right)
            for address in fills.keys() | exported_fills.keys():
                assert fills.get(address) == exported_fills.get(address), (
                    source, language, "background", address, fills.get(address), exported_fills.get(address))
            counts["pages"] += len(before)
            counts["backgrounds"] += len(fills)
            counts["fonts"] += sum(map(len, original.values()))
            counts["printed"] += 1
            counts["published"] += 1
        counts["files"] += 1
        for name in original.keys() | converted.keys():
            left, right = original.get(name, {}), converted.get(name, {})
            for address in left.keys() | right.keys():
                counts["cells"] += 1
                if left.get(address) != right.get(address):
                    assert not strict, (source, language, name, address, left.get(address), right.get(address))
                    counts["ordinary_differences"] += 1
    manifest.write_text(json.dumps(counts))


def display(office, work, language, cases):
    env = dict(os.environ, LANG=language + ".UTF-8", LANGUAGE=language,
               LC_ALL=language + ".UTF-8", GSETTINGS_BACKEND="memory")
    with tempfile.TemporaryDirectory(dir=work) as name:
        manifest = Path(name) / "inputs.json"
        manifest.write_text(json.dumps(cases))
        subprocess.run([sys.executable, __file__, "--office", office,
                        "--display", manifest, "--language", language],
                       check=True, timeout=120, env=env)
        return json.loads(manifest.read_text())


def compare(baseline, cli, office, work, pairs, jobs, inspect_ordinary=False):
    totals = Counter()
    pending = []
    with ThreadPoolExecutor(jobs) as pool:
        def run(item):
            return check(baseline, cli, work, *item, inspect_ordinary)
        for row, render in pool.map(run, enumerate(pairs)):
            totals.update(row["counts"])
            if render:
                pending.append(render)
            print(json.dumps(row), flush=True)
    assert totals["requests"], "no input cases"
    print(json.dumps(dict(summary=totals)), flush=True)
    if pending:
        for lang in LOCALES:
            results = Counter()
            for start in range(0, len(pending), 32):
                results.update(display(office, work, lang, pending[start:start + 32]))
            assert results["printed"] == results["published"] == totals["strict"]
            print(json.dumps(dict(locale=lang, counts=results)), flush=True)
    return totals


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--cli", type=Path)
    parser.add_argument("--baseline", type=Path)
    parser.add_argument("--office", type=Path, required=True)
    parser.add_argument("--pairs", type=Path)
    parser.add_argument("--no-tracked", action="store_true")
    parser.add_argument("--jobs", type=int, default=1, choices=range(1, 9))
    parser.add_argument("--display", type=Path, help=argparse.SUPPRESS)
    parser.add_argument("--language", choices=LOCALES, help=argparse.SUPPRESS)
    parser.add_argument("inputs", nargs="*", type=Path)
    args = parser.parse_args()
    if args.display:
        display_batch(args.office, args.display, args.language)
        os._exit(0)
    if not args.cli or not args.baseline:
        parser.error("supply --cli and --baseline")
    with tempfile.TemporaryDirectory() as name:
        work = Path(name)
        pairs = dict.fromkeys(cases(args.inputs, args.pairs, not args.no_tracked))
        if not args.no_tracked:
            pairs.update(dict.fromkeys(value_controls(work)))
        compare(args.baseline, args.cli, args.office, work, pairs, args.jobs)


if __name__ == "__main__":
    main()
