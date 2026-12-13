"""Check every ordinary mask package against a reference and strict displays
against Calc in en_US, de_DE and zh_TW. Both CLIs need ODS output enabled.

Use PyUNO with --office, --baseline and --cli. With no Excel inputs, generate
the standard format controls. --sweep selects the larger separator matrix.
"""

import argparse
from pathlib import Path
import tempfile
from zipfile import ZIP_DEFLATED, ZipFile

if __package__:
    from . import odf_default_cases, odf_format_cases, test_odf_compatibility as gate
else:
    import odf_default_cases
    import odf_format_cases
    import test_odf_compatibility as gate


def template(folder):
    """A minimal independent XLSX input for the generated format controls."""
    base = folder / "base.xlsx"
    rels = "http://schemas.openxmlformats.org/package/2006/relationships"
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xml = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    types = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    with ZipFile(base, "w", ZIP_DEFLATED) as book:
        book.writestr("[Content_Types].xml", (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{types}.sheet.main+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{types}.styles+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{types}.worksheet+xml"/>'
            '</Types>'))
        book.writestr("_rels/.rels", (
            f'<Relationships xmlns="{rels}"><Relationship Id="rId1" '
            f'Type="{office}/officeDocument" Target="xl/workbook.xml"/></Relationships>'))
        book.writestr("xl/workbook.xml", (
            f'<workbook xmlns="{xml}" xmlns:r="{office}"><sheets>'
            '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'))
        book.writestr("xl/_rels/workbook.xml.rels", (
            f'<Relationships xmlns="{rels}"><Relationship Id="rId1" '
            f'Type="{office}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{office}/styles" Target="styles.xml"/></Relationships>'))
        # The generator fills these entries with one format and its test values.
        book.writestr("xl/styles.xml", "")
        book.writestr("xl/worksheets/sheet1.xml", "")
    return base


def generated(work, sweep):
    base = template(work)
    controls = odf_format_cases.sweep if sweep else odf_format_cases.masks
    for i, (code, values) in enumerate(controls()):
        path = work / f"case-{i}.xlsx"
        yield odf_default_cases.formatted_workbook(base, path, [(v, code) for v in values])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--office", type=Path, required=True)
    parser.add_argument("--cli", type=Path, required=True)
    parser.add_argument("--baseline", type=Path, required=True)
    parser.add_argument("--sweep", action="store_true")
    parser.add_argument("--jobs", type=int, default=1, choices=range(1, 9))
    parser.add_argument("inputs", nargs="*", type=Path)
    args = parser.parse_args()
    if args.inputs and args.sweep:
        parser.error("--sweep generates its own workbooks")
    with tempfile.TemporaryDirectory() as name:
        work = Path(name)
        if args.inputs:
            sources = [source.resolve() for path in args.inputs
                       for source in (sorted(path.iterdir()) if path.is_dir() else [path])
                       if source.suffix.lower() in (".xlsx", ".xls", ".xlsb")]
        else:
            sources = generated(work, args.sweep)
        pairs = [(source, "ods") for source in sources]
        totals = gate.compare(args.baseline, args.cli, args.office, work, pairs, args.jobs,
                              inspect_ordinary=True)
        assert totals["ordinary"], "no ODS exports, check the reference and candidate features"


if __name__ == "__main__":
    main()
