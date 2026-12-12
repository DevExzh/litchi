"""Differential test for strict spreadsheet and presentation conversions.

Run with a Python interpreter with PyUNO installed, --cli pointing to the
litchi executable and --office pointing to a LibreOffice program directory.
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


def inputs(extra):
    root = Path(__file__).resolve().parents[1]
    tracked = subprocess.check_output(["git", "ls-files", "-z", "test-data"], cwd=root)
    files = [root / os.fsdecode(name) for name in tracked.split(b"\0") if name]
    for path in extra:
        files.extend(sorted(path.iterdir()) if path.is_dir() else [path])
    return list(dict.fromkeys(p.resolve() for p in files if p.suffix.lower() in (".ods", ".odp")))


def declared_grid(path):
    """Include blank runs and their outside edges as well as content cells."""
    ns = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    with zipfile.ZipFile(path) as package:
        xml = ElementTree.fromstring(package.read("content.xml"))
    result = []
    for table in xml.findall(".//{*}spreadsheet/" + ns + "table"):
        points = {(c, r) for r in range(3) for c in range(4)}
        row = 0
        for line in table.iter(ns + "table-row"):
            end_row = row + int(line.get(ns + "number-rows-repeated", 1))
            col = 0
            for cell in line:
                if cell.tag not in (ns + "table-cell", ns + "covered-table-cell"):
                    continue
                end_col = col + int(cell.get(ns + "number-columns-repeated", 1))
                for x in (col, end_col - 1, end_col):
                    for y in (row, end_row - 1, end_row):
                        if 0 <= x < 16384 and 0 <= y < 1048576:
                            points.add((x, y))
                col = end_col
            row = end_row
        result.append(points)
    return result


def slide_digest(doc):
    names = [page.Name for page in doc.DrawPages]

    def target(value):
        if value.startswith("#") and value[1:] in names:
            return names.index(value[1:])
        match = re.fullmatch(r"(?:\.\./)?slides/slide(\d+)\.xml", value)
        return int(match[1]) - 1 if match else value

    def content(shapes):
        for shape in shapes:
            if shape.supportsService("com.sun.star.drawing.GroupShape"):
                yield from content(shape)
            elif shape.ShapeType == "com.sun.star.drawing.TableShape":
                model = shape.Model
                for row in range(model.Rows.Count):
                    for col in range(model.Columns.Count):
                        yield model.getCellByPosition(col, row).String
            else:
                text = getattr(shape, "String", "")
                if text:
                    yield text
                bookmark = getattr(shape, "Bookmark", "")
                if bookmark:
                    yield {"jump": target(bookmark)}
                if text and hasattr(shape, "createEnumeration"):
                    for paragraph in shape:
                        for run in paragraph:
                            url = getattr(run, "HyperLinkURL", "")
                            if url:
                                yield {"link": target(url)}

    # The notes body can be split across frames or joined with line breaks.
    return [{"name": p.Name, "content": list(content(p)),
             "notes": [line for item in content(p.NotesPage)
                       for line in (item.split("\n") if isinstance(item, str) else [item])]}
            for p in doc.DrawPages]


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
        points = set(grid[i]) if i < len(grid) else set()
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
            cells[f"{col},{row}"] = {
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
            "cells": cells,
        })
    return result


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
    options = []
    for key, value in [("Hidden", True), ("ReadOnly", True), ("MacroExecutionMode", 0),
                       ("UpdateDocMode", 0), ("AsTemplate", False)]:
        prop = PropertyValue()
        prop.Name, prop.Value = key, value
        options.append(prop)
    for source, targets in jobs:
        grid = declared_grid(source) if source.suffix.lower() == ".ods" else None
        for path in [source, *targets]:
            doc = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, tuple(options))
            if not doc:
                raise AssertionError(f"Cannot reopen {path}")
            try:
                digest = slide_digest(doc) if grid is None else book_digest(doc, grid, formatter)
                yield digest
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
        if not math.isclose(left, right, rel_tol=1e-12, abs_tol=1e-12):
            yield path, left, right
    elif left != right:
        yield path, left, right


def compare(cli, files, office, work):
    counts = collections.Counter(inputs=len(files))
    pending = []
    seed = b"retain this file on refusal"
    for index, source in enumerate(files):
        targets = []
        formats = ("xls", "xlsx", "xlsb") if source.suffix.lower() == ".ods" else ("ppt", "pptx")
        for fmt in formats:
            counts["requests"] += 1
            output = work / f"{index}.{fmt}"
            output.write_bytes(seed)
            call = subprocess.run([cli, "convert", "--fail-on-loss", source, output],
                                  capture_output=True, text=True, timeout=120)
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
                counts["reopened"] += 1
                diff = list(differences(original, next(data)))
                if diff:
                    print(json.dumps([str(source), output.suffix, diff[:12]]), flush=True)
                    counts["different"] += 1
                else:
                    counts["matched"] += 1
    print(json.dumps(counts, sort_keys=True), flush=True)
    assert counts["reopened"] and not counts["different"], counts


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
        compare(args.cli, inputs(args.extra), args.office, Path(work))


if __name__ == "__main__":
    main()
