"""Differential test for strict spreadsheet and presentation conversions.

Run with a Python interpreter with PyUNO installed, --cli pointing to the
litchi executable and --office pointing to a LibreOffice program directory.
The oracle needs fontTools, Pillow and Poppler (pdfinfo, pdftotext, pdftocairo
and pdftoppm). It runs paired digest controls, positive rendering cases and
generated regression cases.
Tracked ODS and ODP inputs are always included. Additional files or directories
can be supplied as positional arguments. Input directories are nonrecursive.
"""

import argparse
import collections
import ctypes
import json
import math
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import zipfile
from xml.etree import ElementTree


if __package__:
    from . import odf_pdf
else:
    import odf_pdf


def inputs(extra):
    root = Path(__file__).resolve().parents[1]
    tracked = subprocess.check_output(["git", "ls-files", "-z", "test-data"], cwd=root)
    files = [root / os.fsdecode(name) for name in tracked.split(b"\0") if name]
    for path in extra:
        files.extend(sorted(path.iterdir()) if path.is_dir() else [path])
    return list(dict.fromkeys(p.resolve() for p in files if p.suffix.lower() in (".ods", ".odp")))


def band_points(start, end, limit):
    """Sample both boundaries, an interior point and the first outside position."""
    return {i for i in (start, (start + end) // 2, end - 1, end) if 0 <= i < limit}


class Grid(set):
    def __init__(self):
        super().__init__((c, r) for r in range(3) for c in range(4))
        self.rows = set()
        self.columns = set()


def declared_grid(path):
    """Include blank row and column bands even when no cell refers to them."""
    ns = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    with zipfile.ZipFile(path) as package:
        xml = ElementTree.fromstring(package.read("content.xml"))
    result = []
    for table in xml.findall(".//{*}spreadsheet/" + ns + "table"):
        grid = Grid()
        col = 0
        for band in table.iter(ns + "table-column"):
            end = col + int(band.get(ns + "number-columns-repeated", 1))
            for x in band_points(col, end, 16384):
                grid.add((x, 0))
                if x < end:
                    grid.columns.add(x)
            col = end
        row = 0
        for line in table.iter(ns + "table-row"):
            end_row = row + int(line.get(ns + "number-rows-repeated", 1))
            rows = band_points(row, end_row, 1048576)
            grid.rows.update(y for y in rows if y < end_row)
            grid.update((0, y) for y in rows)
            col = 0
            for cell in line:
                if cell.tag not in (ns + "table-cell", ns + "covered-table-cell"):
                    continue
                end_col = col + int(cell.get(ns + "number-columns-repeated", 1))
                grid.update((x, y) for x in band_points(col, end_col, 16384) for y in rows)
                col = end_col
            row = end_row
        result.append(grid)
    return result


def attributes(obj, keys):
    result = {}
    for name in keys.split():
        value = getattr(obj, name, None)
        if value is not None:
            result[name] = getattr(value, "value", value)
    return result


def typography(obj):
    return attributes(obj, "CharFontName CharHeight CharWeight CharPosture CharColor "
                      "CharUnderline CharStrikeout CharEscapement")


def paragraphs(obj):
    if not getattr(obj, "String", "") or not hasattr(obj, "createEnumeration"):
        return []
    return [[(run.String, typography(run), getattr(run, "HyperLinkURL", ""))
             for run in paragraph] for paragraph in obj]


def border_styles(cell):
    edges = {}
    for edge in ("Left", "Top", "Right", "Bottom"):
        line = getattr(cell, edge + "Border2", None) or getattr(cell, edge + "Border", None)
        if line and (line.OuterLineWidth or line.InnerLineWidth):
            edges[edge] = attributes(line, "InnerLineWidth OuterLineWidth LineWidth LineStyle Color")
    return edges


def shape_digest(shape, names):
    kind = shape.ShapeType
    result = {"kind": kind, "bounds": [shape.Position.X, shape.Position.Y,
                                       shape.Size.Width, shape.Size.Height]}
    result.update(attributes(shape, "ZOrder RotateAngle CornerRadius FillStyle LineStyle"))
    if result.get("FillStyle") != "NONE":
        result.update(attributes(shape, "FillColor FillTransparence"))
    if result.get("LineStyle") != "NONE":
        result.update(attributes(shape, "LineColor LineWidth LineTransparence"))
    text = getattr(shape, "String", "")
    if text:
        result.update(text=text, paragraphs=paragraphs(shape))
        result.update(attributes(shape, "TextHorizontalAdjust TextVerticalAdjust"))
    bookmark = getattr(shape, "Bookmark", "")
    if bookmark:
        if bookmark.startswith("#") and bookmark[1:] in names:
            bookmark = names.index(bookmark[1:])
        else:
            match = re.fullmatch(r"(?:\.\./)?slides/slide(\d+)\.xml", bookmark)
            if match:
                bookmark = int(match[1]) - 1
        result["jump"] = bookmark
    if shape.supportsService("com.sun.star.drawing.GroupShape"):
        result["children"] = [shape_digest(s, names) for s in shape]
    elif kind.endswith("TableShape"):
        table = shape.Model
        result["widths"] = [c.Width for c in table.Columns]
        result["heights"] = [r.Height for r in table.Rows]
        result["cells"] = []
        for row in range(table.Rows.Count):
            cells = []
            for col in range(table.Columns.Count):
                cell = table.getCellByPosition(col, row)
                item = attributes(cell, "String IsMerged RowSpan ColumnSpan FillColor BackColor")
                item.update(paragraphs=paragraphs(cell), borders=border_styles(cell))
                cells.append(item)
            result["cells"].append(cells)
    elif "GraphicObject" in kind:
        graphic = getattr(shape, "Graphic", None)
        result["graphic"] = bool(graphic)
        if graphic:
            result["pixels"] = [graphic.SizePixel.Width, graphic.SizePixel.Height]
    elif "OLE2" in kind:
        data = getattr(getattr(shape, "Model", None), "Data", None)
        if data is not None and hasattr(data, "Data"):
            result["chart"] = [list(row) for row in data.Data]
    elif "Media" in kind:
        result["media"] = bool(getattr(shape, "MediaURL", ""))
    return result


def slide_digest(doc):
    names = [page.Name for page in doc.DrawPages]
    result = []
    for page in doc.DrawPages:
        item = attributes(page, "Name Visible Width Height IsBackgroundVisible")
        background = page.Background or page.MasterPage.Background
        if background and getattr(background, "FillStyle", None):
            item["background"] = attributes(background, "FillStyle FillColor FillTransparence")
        item["shapes"] = [shape_digest(s, names) for s in page]
        item["master"] = [shape_digest(s, names) for s in page.MasterPage
                          if not getattr(s, "IsEmptyPresentationObject", False)]
        item["notes"] = [shape_digest(s, names) for s in page.NotesPage
                         if getattr(s, "String", "") or "GraphicObject" in s.ShapeType]
        result.append(item)
    return result


def destination(uri, names, sheets):
    """Compare hyperlink destinations across the two range grammars."""
    if not uri.startswith("#") or uri[1:] in names:
        return uri
    location = uri[1:]
    for sheet in sorted(sheets, key=len, reverse=True):
        for prefix in ("'" + sheet.replace("'", "''") + "'", sheet):
            if location == prefix:
                return sheet, "A1"
            if location.startswith(prefix + "."):
                area = location[len(prefix) + 1:].replace(":" + prefix + ".", ":").replace(":.", ":")
                return sheet, area.replace("$", "")
    return uri


def precedents(cell):
    # Excel adds absolute sheet markers and shortens same-sheet ranges.
    # Compare resolved addresses, independently of formula syntax.
    return sorted((a.Sheet, a.StartColumn, a.StartRow, a.EndColumn, a.EndRow)
                  for a in cell.queryPrecedents(False).getRangeAddresses())


def book_digest(doc, grid, formatter):
    doc.calculateAll()
    formatter.attachNumberFormatsSupplier(doc)
    names = {}
    for name in doc.NamedRanges.ElementNames:
        definition = doc.NamedRanges.getByName(name).Content
        # BIFF8 uses empty NAME records as future-function tokens. They
        # have no range or expression binding in the reopened workbook.
        if definition or not name.startswith("_xlfn_"):
            names[name] = definition
    result = {"names": names, "sheets": []}
    sheets = list(doc.Sheets.ElementNames)
    styles = doc.StyleFamilies.getByName("CellStyles")
    for i, sheet in enumerate(doc.Sheets):
        declared = grid[i] if i < len(grid) else Grid()
        points = set(declared)
        # VALUE, DATETIME, STRING and FORMULA, including cells beyond the source grid.
        for area in sheet.queryContentCells(1 | 2 | 4 | 16).getRangeAddresses():
            for row in range(area.StartRow, area.EndRow + 1):
                points.update((col, row) for col in range(area.StartColumn, area.EndColumn + 1))
        cells = {}
        for col, row in sorted(points):
            cell = sheet.getCellByPosition(col, row)
            lock = cell.CellProtection
            cf = []
            for entry in cell.ConditionalFormat:
                effect = None
                if styles.hasByName(entry.StyleName):
                    style = styles.getByName(entry.StyleName)
                    effect = (style.CellBackColor, style.CharStrikeout,
                              formatter.convertNumberToString(style.NumberFormat, cell.Value))
                cf.append((entry.Operator.value, entry.Formula1, entry.Formula2, effect))
            fields = [destination(f.URL, result["names"], sheets)
                      for f in cell.TextFields if hasattr(f, "URL")]
            formula = cell.Type.value == "FORMULA"
            kind = cell.FormulaResultType.value if formula else cell.Type.value
            cursor = sheet.createCursorByRange(cell)
            cursor.collapseToMergedArea()
            area = cursor.RangeAddress
            cells[f"{col},{row}"] = {
                "merge": [area.StartColumn, area.StartRow, area.EndColumn, area.EndRow],
                "formula": cell.Formula if formula else None,
                "format": doc.NumberFormats.getByKey(cell.NumberFormat).FormatString,
                "borders": border_styles(cell),
                "font": typography(cell) if kind != "EMPTY" else {},
                "runs": paragraphs(cell) if kind == "TEXT" else [],
                "alignment": attributes(cell, "HoriJustify VertJustify RotateAngle IsTextWrapped "
                                        "ShrinkToFit") if kind != "EMPTY" else {},
                "value": cell.Value if kind == "VALUE" else cell.String,
                "kind": kind, "display": cell.String, "error": cell.Error,
                "lock": (lock.IsLocked, lock.IsHidden, lock.IsFormulaHidden),
                "fill": cell.CellBackColor, "conditional": cf,
                "references": precedents(cell) if formula else None, "links": fields,
            }
        result["sheets"].append({
            "name": sheet.Name, "visible": sheet.IsVisible, "protected": sheet.isProtected(),
            "rows": {str(j): (sheet.Rows[j].IsVisible, sheet.Rows[j].IsFiltered)
                     for j in sorted({row for _, row in points})},
            "columns": {str(j): sheet.Columns[j].IsVisible for j in sorted({col for col, _ in points})},
            "heights": {str(j): sheet.Rows[j].Height for j in sorted(getattr(declared, "rows", ()))
                        if sheet.Rows[j].IsVisible},
            "widths": {str(j): sheet.Columns[j].Width for j in sorted(getattr(declared, "columns", ()))
                       if sheet.Columns[j].IsVisible},
            "objects": [shape_digest(s, []) for s in sheet.DrawPage],
            "print": [(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow) for a in sheet.PrintAreas],
            "cells": cells,
        })
    return result


def render(doc, path, prop, uno):
    """Hash actual raster output from every exported page, including hidden slides."""
    pdf = path.with_suffix(".pdf")
    spreadsheet = doc.supportsService("com.sun.star.sheet.SpreadsheetDocument")
    options = uno.Any("[]com.sun.star.beans.PropertyValue", (prop("ExportHiddenSlides", True),))
    doc.storeToURL(pdf.as_uri(), (prop("FilterName", "calc_pdf_Export" if spreadsheet
                                     else "impress_pdf_Export"), prop("FilterData", options),
                                 prop("Overwrite", True)))
    try:
        return odf_pdf.pages(pdf, spreadsheet)
    finally:
        pdf.unlink(missing_ok=True)


def snapshots(office, profile, jobs):
    import uno
    from com.sun.star.beans import PropertyValue

    # In-process LibreOfficeKit avoids a running office or a listening socket.
    lib = ctypes.CDLL(str(office / "libmergedlo.so"), mode=ctypes.RTLD_GLOBAL)
    init = lib.libreofficekit_hook_2
    init.argtypes = [ctypes.c_char_p, ctypes.c_char_p]
    init.restype = ctypes.c_void_p
    if not init(os.fsencode(office), profile.as_uri().encode()):
        raise RuntimeError("LibreOfficeKit initialization failed")
    ctx = uno.getComponentContext()
    desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    formatter = ctx.ServiceManager.createInstanceWithContext("com.sun.star.util.NumberFormatter", ctx)
    def prop(key, value):
        field = PropertyValue()
        field.Name, field.Value = key, value
        return field

    options = (prop("Hidden", True), prop("ReadOnly", True), prop("MacroExecutionMode", 0),
               prop("UpdateDocMode", 0), prop("AsTemplate", False))
    for source, targets in jobs:
        grid = declared_grid(source) if source.suffix.lower() == ".ods" else None
        if source.suffix.lower() == ".xlsx":
            grid = [Grid()]
            grid[0].rows.update((0, 1, 2, 5, 21))
        for path in [source, *targets]:
            doc = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, tuple(options))
            if not doc:
                raise AssertionError(f"Cannot reopen {path}")
            try:
                digest = slide_digest(doc) if grid is None else book_digest(doc, grid, formatter)
                yield {"semantic": digest, "pages": render(doc, profile.parent / "print", prop, uno)}
            finally:
                doc.close(True)


def differences(left, right, path=""):
    if isinstance(left, dict) and isinstance(right, dict):
        for key in sorted(left.keys() | right.keys()):
            if key not in left or key not in right:
                yield path + "/" + key, key in left, key in right
            else:
                yield from differences(left[key], right[key], path + "/" + key)
    elif isinstance(left, list) and isinstance(right, list) and len(left) == len(right):
        for i, (x, y) in enumerate(zip(left, right)):
            yield from differences(x, y, f"{path}/{i}")
    elif isinstance(left, float) and isinstance(right, float):
        tolerance = odf_pdf.TOLERANCE_PT if path.startswith("/pages/") and "/words/" in path else 1e-12
        if not math.isclose(left, right, rel_tol=1e-12, abs_tol=tolerance):
            yield path, left, right
    elif left != right:
        yield path, left, right


def paired_digests(pending, office, work):
    for start in range(0, len(pending), 8):
        jobs = pending[start:start + 8]
        manifest = work / "batch.json"
        manifest.write_text(json.dumps(jobs, default=str))
        subprocess.run([sys.executable, __file__, "--snapshot", manifest, "--office", office],
                       check=True, timeout=120)
        data = iter(json.loads(manifest.read_text()))
        for source, targets in jobs:
            original = next(data)
            for output in targets:
                yield source, output, original, next(data)


def compare(cli, files, office, work, group, required=None):
    counts = collections.Counter(inputs=len(files))
    pending = []
    seed = b"retain this file on refusal"
    for index, source in enumerate(files):
        targets = []
        formats = ("xls", "xlsx", "xlsb") if source.suffix.lower() == ".ods" else ("ppt", "pptx")
        if required is not None:
            formats = required[source]
        elif group in ("layouts", "defaults") and source.suffix == ".odp":
            formats = ("pptx",)
        for fmt in formats:
            counts["requests"] += 1
            output = work / f"{index}.{fmt}"
            output.write_bytes(seed)
            call = subprocess.run([cli, "convert", "--fail-on-loss", source, output],
                                  capture_output=True, text=True, timeout=120)
            if group == "layouts":
                if source.stem in {"explicit0", "unused0", "repeat0-1", "commonMoneystart",
                                   "commonDatestart", "negative-zero"}:
                    # The grid uses the application's default style.
                    assert call.returncode == 5, (source, fmt, call.stderr)
                if call.returncode:
                    reason = {
                        ("multiply", "xls"): "Formulas", ("summary0", "xls"): "Dimensions",
                        ("clip3", "xls"): "Dimensions", ("heading8", "pptx"): "ParagraphFormatting",
                    }.get((source.stem, fmt))
                    if reason:
                        assert reason in call.stderr, (source, fmt, call.stderr)
            if call.returncode:
                assert output.read_bytes() == seed, (source, fmt, call.stderr)
                if call.returncode == 5 and "conversion refused a loss" in call.stderr:
                    counts["loss"] += 1
                elif re.search(r"error\[(corrupt_file|document_protected|limit_exceeded)\]", call.stderr):
                    counts["rejected"] += 1
                else:
                    raise AssertionError((source, fmt, call.stderr))
                continue
            subprocess.run([cli, "get", output, "/", "--depth", "0"], stdout=subprocess.DEVNULL,
                           check=True, timeout=120)
            targets.append(output)
        if targets:
            pending.append((source, targets))

    for source, output, original, reopened in paired_digests(pending, office, work):
        counts["reopened"] += 1
        diff = list(differences(original, reopened))
        if diff:
            print(json.dumps([str(source), output.suffix, diff[:12]]), flush=True)
            counts["different"] += 1
        else:
            counts["matched"] += 1
    print(json.dumps({"group": group, **counts}, sort_keys=True), flush=True)
    assert not counts["different"], counts
    if group == "outside":
        assert counts["loss"] == counts["requests"] > 0, counts
    elif required is not None:
        assert counts["matched"] == counts["requests"] > 0, counts
    if group == "layouts":
        assert counts["inputs"] == 416 and counts["requests"] == 916, counts
        assert counts["loss"] + counts["matched"] == counts["requests"], counts
    if group == "defaults":
        assert counts["inputs"] == 117 and counts["requests"] == 319, counts
        assert counts["loss"] + counts["matched"] == counts["requests"], counts
    if group == "regressions":
        # A malformed-input error must not count as a loss-policy refusal.
        assert counts["inputs"] == 104
        assert counts["loss"] + counts["matched"] == counts["requests"], counts


def ordinary_print_controls(cli, office, work, layouts, defaults):
    """Check the exported binary workbook even when other losses are reported."""
    def export(source, target):
        output = work / (source.name + "." + target)
        subprocess.run([cli, "convert", source, output], check=True, capture_output=True, timeout=120)
        return output

    base = export(work / "layouts/explicit0.ods", "xlsx")
    heights = list(layouts.height_inputs(base, work))
    tracked = Path(__file__).resolve().parents[1] / "test-data"
    validation = tracked / "poi/test-data/spreadsheet/dataValidationTableRange.xlsx"
    protected = tracked / "microsoft-office/excel/excel-interaction-print.xlsx"
    requests = [(src, [export(src, "xlsb")]) for src in [*heights, validation, protected]]
    template = tracked / "poi/test-data/spreadsheet/workbookProtection-sheet_password-2013.xlsx"
    locks = list(defaults.protection_inputs(work, base))
    populated = list(defaults.populated_inputs(work, template))
    assert len(locks) == 16 and len(populated) == 46
    loss = set()
    for src in locks + populated:
        dst = export(src, "xlsb")
        test = work / "strict.xlsb"
        test.write_bytes(b"original")
        proc = subprocess.run([cli, "convert", "--fail-on-loss", src, test],
                              capture_output=True, text=True, timeout=120)
        if proc.returncode:
            assert proc.returncode == 5 and test.read_bytes() == b"original", src
            assert ("Protection" if src in locks else "Dimensions") in proc.stderr, src
            loss.add(src)
        else:
            assert test.read_bytes() == dst.read_bytes(), src
        requests.append((src, [dst]))
    exponent = work / "num-exponent.ods"
    requests.append((exponent, [export(exponent, fmt) for fmt in ("xls", "xlsx", "xlsb")]))
    inherited = {}
    for name in ("normal-X-0", "normal-Money-2", "date-Default0"):
        src = work / "defaults" / (name + ".ods")
        inherited[src] = [export(src, fmt) for fmt in ("xlsx", "xls")]
        requests.append((src, inherited[src]))
    checked = 0
    for src, dst, before, after in paired_digests(requests, office, work):
        left, right = (doc["semantic"]["sheets"][0] for doc in (before, after))
        if src in inherited:
            assert not list(differences(before, after)), (src, dst, next(differences(before, after)))
        elif src in populated:
            if src.stem in ("filled-13-44", "filled-20-30"):
                assert len(before["pages"]) == len(after["pages"]) == 2, src
            if src not in loss:
                assert left["heights"] == right["heights"], src
                assert len(before["pages"]) == len(after["pages"]), src
        elif src in locks:
            assert left["protected"] and right["protected"]
            if src.stem.startswith("normal") or src not in loss:
                for address, cell in left["cells"].items():
                    assert cell["lock"] == right["cells"][address]["lock"], (src, address)
        elif src == protected:
            assert not left["cells"]["1,1"]["lock"][0]
            assert right["protected"] == left["protected"]
            for address, cell in left["cells"].items():
                assert cell["lock"] == right["cells"][address]["lock"], address
        elif src == exponent:
            words = [w[0] for page in after["pages"] for w in page["words"]]
            assert words == ["1.20E+001", "1.23E+004", "0.00E+000"], (dst, words)
        else:
            assert left["heights"] == right["heights"], (src, left["heights"], right["heights"])
            if src != validation:
                assert len(before["pages"]) == len(after["pages"]), src
        checked += 1
    print(json.dumps({"group": "ordinary", "checked": checked}))


def controls(cli, office, work):
    if __package__:
        from . import odf_default_cases as defaults
        from . import odf_render_samples as samples, odf_render_profiles as profiles, odf_print_cases as layouts
    else:
        import odf_default_cases as defaults
        import odf_render_samples as samples, odf_render_profiles as profiles, odf_print_cases as layouts

    pairs = [(left, [right]) for left, right in samples.controls(work)]
    assert len(pairs) == 18
    changed = 0
    for left, right, before, after in paired_digests(pairs, office, work):
        assert next(differences(before["semantic"], after["semantic"]), None), (left, right)
        changed += len(before["pages"]) != len(after["pages"]) or any(
            a[dpi] != b[dpi] for a, b in zip(before["pages"], after["pages"])
            for dpi in ("90", "200"))
    print(json.dumps({"group": "controls", "distinguished": len(pairs), "raster_changes": changed}))
    # Guard against a policy that just refuses all inputs.
    required = dict(samples.accepted(work))
    required.update(profiles.accepted(work))
    formerly = {p: required.pop(p) for p in list(required) if p.suffix == ".ods"}
    compare(cli, list(formerly), office, work, "outside", formerly)
    stated = work / "explicit"
    stated.mkdir()
    cases = list(defaults.explicit(stated))
    required.update({path: ("xlsx",) for path in cases})
    compare(cli, list(required), office, work, "positive", required)
    variants = work / "defaults"
    variants.mkdir()
    probes = defaults.inheritance(variants)
    inert = list(defaults.inert(variants))
    compare(cli, probes + inert, office, work, "defaults")
    # Ensure a refusal is not introduced (or hidden) by an inert declaration.
    for group in [cases, inert]:
        for target in ("xls", "xlsx", "xlsb"):
            decisions = set()
            for path in group:
                out = work / ("inert." + target)
                out.write_bytes(b"original")
                call = subprocess.run([cli, "convert", "--fail-on-loss", "--no-verify-output", path, out],
                                      capture_output=True, text=True, timeout=120)
                decisions.add((call.returncode, call.stderr, out.read_bytes()))
            assert len(decisions) == 1 and call.returncode in (0, 5), (path, target, call.stderr)
    outside = dict(profiles.refused(work))
    compare(cli, list(outside), office, work, "outside", outside)
    compare(cli, list(samples.regression_inputs(work)), office, work, "regressions")
    compare(cli, layouts.generate(work / "layouts"), office, work, "layouts")
    ordinary_print_controls(cli, office, work, layouts, defaults)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--cli", type=Path)
    parser.add_argument("--office", required=True, type=Path)
    parser.add_argument("--snapshot", type=Path, help=argparse.SUPPRESS)
    parser.add_argument("extra", nargs="*", type=Path)
    args = parser.parse_args()
    if args.snapshot:
        jobs = [(Path(src), list(map(Path, targets)))
                for src, targets in json.loads(args.snapshot.read_text())]
        data = list(snapshots(args.office, args.snapshot.parent / "profile", jobs))
        args.snapshot.write_text(json.dumps(data))
        # Exit the isolated office process before PyUNO module teardown.
        os._exit(0)
    if not args.cli:
        parser.error("supply --cli")
    with tempfile.TemporaryDirectory() as work:
        controls(args.cli, args.office, Path(work))
        compare(args.cli, inputs(args.extra), args.office, Path(work), "corpus")


if __name__ == "__main__":
    main()
