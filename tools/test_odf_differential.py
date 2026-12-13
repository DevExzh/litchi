"""Compare permissive spreadsheet outputs using an independent Calc reader.

Run with PyUNO, --office, --baseline and --cli plus input files or directories.
For a baseline without ODS imports, supply --ods-reference with a converter
that supports those imports. Results identify each use of that reference.
"""

import argparse
import collections
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unittest

if __package__:
    from . import test_strict_odf_conversion as gate
else:
    import test_strict_odf_conversion as gate


def workbook(doc, grid, pdf, prop):
    doc.calculateAll()
    result = {}
    for i, sheet in enumerate(doc.Sheets):
        prefix = f"{i}/"
        result[prefix + "protected"] = sheet.isProtected()
        # Include unstored blanks beyond the formatted row and column bands.
        points = {(col, row) for row in range(9) for col in range(8)}
        rows = set(range(55))
        if i < len(grid):
            points.update(grid[i])
            rows.update(grid[i].rows)
        for area in sheet.queryContentCells(1 | 2 | 4 | 16).getRangeAddresses():
            for row in range(area.StartRow, area.EndRow + 1):
                points.update((col, row) for col in range(area.StartColumn, area.EndColumn + 1))
        for col, row in points:
            rows.add(row)
            lock = sheet.getCellByPosition(col, row).CellProtection
            for field in ("IsLocked", "IsHidden", "IsFormulaHidden"):
                result[f"{prefix}{col},{row}/{field}"] = getattr(lock, field)
        for index in rows:
            band = sheet.Rows[index]
            result[f"{prefix}height/{index}"] = band.Height
            result[f"{prefix}visible/{index}"] = band.IsVisible

    pdf.unlink(missing_ok=True)
    doc.storeToURL(pdf.as_uri(), (prop("FilterName", "calc_pdf_Export"), prop("Overwrite", True)))
    info = subprocess.check_output(["pdfinfo", pdf], env=dict(os.environ, LC_ALL="C"), timeout=60)
    result["pages"] = int(re.search(rb"(?m)^Pages:\s+(\d+)", info)[1])
    return result


def regressions(source, before, after):
    for key in source.keys() | before.keys() | after.keys():
        if after.get(key) in (source.get(key), before.get(key)):
            continue
        if key == "pages" or "/height/" in key:
            if key in source and key in before and key in after:
                if abs(after[key] - source[key]) <= abs(before[key] - source[key]):
                    continue
        yield key, source.get(key), before.get(key), after.get(key)


def measure(office, work, jobs):
    desktop, options, prop, _, _ = gate.open_office(office, work / "profile")
    for src, reference, candidate, fallback in jobs:
        path = Path(src)
        grid = gate.declared_grid(path) if path.suffix.lower() == ".ods" else []
        values = []
        for name in (src, reference, candidate):
            doc = desktop.loadComponentFromURL(Path(name).as_uri(), "_blank", 0, options)
            if not doc:
                raise AssertionError(f"Cannot reopen {name}")
            try:
                values.append(workbook(doc, grid, work / "sheet.pdf", prop))
            finally:
                doc.close(True)
        source, before, after = values
        changes = list(regressions(*values))
        # Keep pre-existing discrepancies visible even when the two
        # converters agree. Count each cell once across the three flags.
        lock_keys = [key for key in source if key.endswith(
            ("/IsLocked", "/IsHidden", "/IsFormulaHidden"))]
        different_locks = [len({key.rsplit("/", 1)[0] for key in lock_keys
                                if result.get(key) != source[key]})
                           for result in (before, after)]
        yield dict(source=src, target=Path(candidate).suffix[1:], fallback=fallback,
                   pages=[v["pages"] for v in values], equal=before == after,
                   cells=sum(k.endswith("/IsLocked") for k in source),
                   differing_locks=different_locks,
                   differing_heights=[sum(doc.get(key) != value for key, value in source.items()
                                          if "/height/" in key) for doc in (before, after)],
                   regressions=len(changes), examples=changes[:5])


def export(cli, source, output):
    return subprocess.run([cli, "convert", source, output], text=True, capture_output=True,
                          timeout=120)


def compare(cli, baseline, office, work, files, ods_reference=None):
    tasks = []
    counts = collections.Counter()
    for i, path in enumerate(files):
        targets = ("xlsb",) if path.suffix.lower() == ".xlsx" else ("xlsx", "xls", "xlsb")
        for fmt in targets:
            previous = work / f"base-{i}.{fmt}"
            current = work / f"candidate-{i}.{fmt}"
            call = export(baseline, path, previous)
            fallback = False
            if (call.returncode and path.suffix.lower() == ".ods" and ods_reference
                    and re.search("NotImplemented|not implemented|unsupported_capability|"
                                  "unsupported_format|not a recognized document",
                                  call.stderr, re.IGNORECASE)):
                call = export(ods_reference, path, previous)
                fallback = True
            candidate = export(cli, path, current)
            if call.returncode:
                # Protected and malformed controls may have no workbook
                # to reopen. Track identical ingress errors separately.
                rejected = re.match(r"error\[(document_protected|corrupt_file|unsupported_format)\]",
                                    call.stderr)
                assert rejected and candidate.returncode == call.returncode, (path, fmt, call.stderr)
                assert candidate.stderr == call.stderr, (path, fmt, candidate.stderr)
                assert not current.exists() and not previous.exists(), (path, fmt)
                counts["rejected"] += 1
                print(json.dumps(dict(source=str(path), target=fmt, rejection=rejected[1],
                                      fallback=fallback)), flush=True)
                continue
            assert candidate.returncode == 0, (path, fmt, candidate.stderr)
            tasks.append((path, previous, current, fallback))

    for start in range(0, len(tasks), 8):
        batch = tasks[start:start + 8]
        manifest = work / "differential.json"
        manifest.write_text(json.dumps(batch, default=str))
        subprocess.run([sys.executable, __file__, "--office", office, "--measure", manifest],
                       check=True, timeout=120)
        results = json.loads(manifest.read_text())
        assert len(results) == len(batch)
        for row in results:
            print(json.dumps(row), flush=True)
            counts["checked"] += 1
            counts["fallback"] += row["fallback"]
            counts["regressions"] += row["regressions"]
    print(json.dumps({"group": "differential", **counts}), flush=True)
    assert counts["checked"] + counts["rejected"] > 0 and not counts["regressions"], counts


def compare_controls(cli, baseline, office, work, base):
    if __package__:
        from . import odf_default_cases as defaults, odf_print_cases as layouts
    else:
        import odf_default_cases as defaults, odf_print_cases as layouts

    tracked = Path(__file__).resolve().parents[1] / "test-data"
    poi = tracked / "poi/test-data/spreadsheet"
    template = poi / "workbookProtection-sheet_password-2013.xlsx"
    locks = list(defaults.protection_inputs(work, base))
    inactive = list(defaults.inactive_parents(work, locks))
    assert len(inactive) == 6
    for source in inactive:
        out = work / "inactive.xlsb"
        for verify in ([], ["--no-verify-output"]):
            out.write_bytes(b"previous")
            proc = subprocess.run([cli, "convert", "--fail-on-loss", *verify, source, out],
                                  text=True, capture_output=True, timeout=120)
            assert proc.returncode == 5 and "CellStyles" in proc.stderr, (source, proc.stderr)
            assert out.read_bytes() == b"previous"
    files = [*layouts.height_inputs(base, work), *locks, *defaults.populated_inputs(work, template),
             *inactive, poi / "dataValidationTableRange.xlsx",
             tracked / "microsoft-office/excel/excel-interaction-print.xlsx"]
    compare(cli, baseline, office, work, files)


class DifferentialControls(unittest.TestCase):
    def test_reject_new_differences_per_property(self):
        source = {"pages": 2, "0/height/1": 552, "0/1,2/IsLocked": False,
                  "0/2,3/IsHidden": True, "0/3,4/IsFormulaHidden": True}
        baseline = dict(source, **{"0/height/1": 556})
        for key, value in zip(source, (1, 529, True, False, False)):
            changed = {**baseline, key: value}
            self.assertEqual([entry[0] for entry in regressions(source, baseline, changed)], [key])
        self.assertFalse(list(regressions(source, baseline, source)))
        self.assertFalse(list(regressions(source, baseline, baseline)))
        closer = {**baseline, "0/height/1": 550}
        self.assertFalse(list(regressions(source, baseline, closer)))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--baseline", type=Path)
    parser.add_argument("--cli", type=Path)
    parser.add_argument("--ods-reference", type=Path)
    parser.add_argument("--office", required=True, type=Path)
    parser.add_argument("--measure", type=Path, help=argparse.SUPPRESS)
    parser.add_argument("inputs", nargs="*", type=Path)
    args = parser.parse_args()
    if args.measure:
        jobs = json.loads(args.measure.read_text())
        args.measure.write_text(json.dumps(list(measure(args.office, args.measure.parent, jobs))))
        os._exit(0)
    if not args.cli or not args.baseline or not args.inputs:
        parser.error("supply --baseline, --cli and spreadsheet inputs")
    files = [f.resolve() for p in args.inputs for f in (sorted(p.iterdir()) if p.is_dir() else [p])
             if f.suffix.lower() in {".ods", ".xlsx"}]
    with tempfile.TemporaryDirectory() as work:
        compare(args.cli, args.baseline, args.office, Path(work), files, args.ods_reference)


if __name__ == "__main__":
    main()
