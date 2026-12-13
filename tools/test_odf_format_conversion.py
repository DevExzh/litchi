"""Check ordinary Excel-to-ODS styles against the source and a reference CLI.

Run with PyUNO, --office, --cli and --baseline. The reference CLI needs ODS
output enabled. Without paths the test builds one workbook per format.
Use --sweep to exercise the larger separator and precision matrix.
Optional input directories contain single-column XLS, XLSB or XLSX controls.
"""

import argparse
import collections
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from zipfile import ZipFile

if __package__:
    from . import odf_default_cases as cases, odf_format_cases, odf_print_cases
    from .test_strict_odf_conversion import open_office
else:
    import odf_default_cases as cases
    import odf_format_cases
    import odf_print_cases
    from test_strict_odf_conversion import open_office


def export(cli, source, destination):
    call = subprocess.run([cli, "convert", source, destination], text=True,
                          capture_output=True, timeout=120)
    assert call.returncode == 0, (source, destination, call.stderr)
    return destination


def generated(cli, work, sweep):
    base = export(cli, odf_print_cases.book(work, "amount"), work / "base.xlsx")
    controls = odf_format_cases.sweep if sweep else odf_format_cases.masks
    for i, (code, values) in enumerate(controls()):
        path = cases.formatted_workbook(base, work / f"case-{i}.xlsx",
                                        [(value, code) for value in values])
        yield path, code, len(values)


def observe(desktop, options, path, count):
    doc = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, options)
    assert doc, path
    try:
        doc.calculateAll()
        tab = doc.Sheets[0]
        if count is None:
            rows = tab.queryContentCells(1 | 2 | 4 | 16).getRangeAddresses()
            count = 1 + max(area.EndRow for area in rows if area.StartColumn == 0)
        displays = []
        for row in range(count):
            cell = tab.getCellByPosition(0, row)
            displays.append((cell.String, cell.Value))
        return displays
    finally:
        doc.close(True)


def measure(office, folder, jobs):
    desktop, options, *_ = open_office(office, folder / "profile")
    for source, base, tip, code, count in jobs:
        expected = observe(desktop, options, Path(source), count)
        before, after = [observe(desktop, options, Path(p), len(expected)) for p in (base, tip)]
        # Each input has one mask. Compare the entire raw style part, so
        # XML canonicalization cannot disguise a serializer difference.
        with ZipFile(base) as main, ZipFile(tip) as candidate:
            identical = main.read("styles.xml") == candidate.read("styles.xml")
        yield dict(source=source, code=code, identical=identical,
                   cells=list(zip(expected, before, after, strict=True)))


def compare(cli, baseline, office, folder, sources):
    counts = collections.Counter()
    failures = []
    for start in range(0, len(sources), 12):
        jobs = []
        for i, (source, code, count) in enumerate(sources[start:start + 12]):
            old = export(baseline, source, folder / f"base-{i}.ods")
            new = export(cli, source, folder / f"current-{i}.ods")
            jobs.append((source, old, new, code, count))
        manifest = folder / "display.json"
        manifest.write_text(json.dumps(jobs, default=str))
        subprocess.run([sys.executable, __file__, "--office", office, "--measure", manifest],
                       check=True, timeout=120)
        results = json.loads(manifest.read_text())
        assert len(results) == len(jobs)
        for item in results:
            print(json.dumps(item), flush=True)
            counts["workbooks"] += 1
            counts["same_style"] += item["identical"]
            for row, (expected, before, after) in enumerate(item["cells"], 1):
                counts["cells"] += 1
                counts["matched"] += after[0] == expected[0]
                counts["baseline_matched"] += before[0] == expected[0]
                if (after[0] != expected[0] and
                        (not item["identical"] or after[0] != before[0])) or (
                        before[1] == expected[1] and after[1] != expected[1]):
                    failures.append((item["source"], item["code"], row, expected, before, after))
    print(json.dumps(dict(counts, failures=len(failures))), flush=True)
    assert counts["cells"] and not failures, failures[:12]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--office", type=Path, required=True)
    parser.add_argument("--cli", type=Path)
    parser.add_argument("--baseline", type=Path)
    parser.add_argument("--sweep", action="store_true")
    parser.add_argument("--measure", type=Path, help=argparse.SUPPRESS)
    parser.add_argument("inputs", nargs="*", type=Path)
    args = parser.parse_args()
    if args.measure:
        jobs = json.loads(args.measure.read_text())
        data = list(measure(args.office, args.measure.parent, jobs))
        args.measure.write_text(json.dumps(data))
        os._exit(0)
    if not args.cli or not args.baseline:
        parser.error("supply --cli and --baseline")
    if args.inputs and args.sweep:
        parser.error("--sweep generates its own workbooks")
    with tempfile.TemporaryDirectory() as name:
        work = Path(name)
        if args.inputs:
            sources = [(source.resolve(), None, None) for path in args.inputs
                       for source in (sorted(path.iterdir()) if path.is_dir() else [path])
                       if source.suffix.lower() in (".xlsx", ".xls", ".xlsb")]
        else:
            sources = list(generated(args.cli, work, args.sweep))
        compare(args.cli, args.baseline, args.office, work, sources)


if __name__ == "__main__":
    main()
