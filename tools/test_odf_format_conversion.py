"""Check every ordinary mask package against a reference and strict displays
against Calc in en_US, de_DE and zh_TW. Both CLIs need ODS output enabled.

Use PyUNO with --office, --baseline and --cli. With no Excel inputs, generate
the standard format controls. --sweep selects the larger separator matrix.
--general tests raw XML values, tab names and default print metrics.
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


def general(work):
    """Exercise the original XML spellings without a spreadsheet writer normalizing them."""
    source = odf_default_cases.formatted_workbook(
        template(work), work / "plain.xlsx", [(1, "")])
    with ZipFile(source) as book:
        parts = {key: book.read(key) for key in book.namelist()}

    def create(name, values, *, size=11, face="Calibri", tab="April", layout=""):
        path = work / f"{name}.xlsx"
        rows = "".join(
            f'<row r="{i}"><c r="A{i}" t="n"><v>{value}</v></c></row>'
            for i, value in enumerate(values, 1))
        sheet = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                 f'{layout}<sheetData>{rows}</sheetData></worksheet>')
        styles = parts["xl/styles.xml"].decode().replace('val="11"', f'val="{size}"')
        with ZipFile(path, "w", ZIP_DEFLATED) as output:
            for key, data in parts.items():
                if key == "xl/workbook.xml":
                    data = data.replace(b'Sheet1', tab.encode())
                elif key == "xl/styles.xml":
                    data = styles.replace("Calibri", face)
                elif key == "xl/worksheets/sheet1.xml":
                    data = sheet
                output.writestr(key, data)
        return path

    yield create("plain-decimals", [
        "0", "1234567", "9271.25", "-231.55", "0.00001", "-0.0001", "-999999",
        "9999999", "99999.9", "-999.99", "1000000", "100.001", "-100.01", "0.99999",
    ])
    for i, raw in enumerate((
        "\n9.2", "\r9.2", "\t9.2", "9.2\n", "9.2\r", "9.2\t", " 9.2 ",
        "\t 9.2 ", " 9.2\t", " \n 9.2 \n", "\n-231.55", "\n1", "\r\n4.25\r\n",
        "\n\t 0.875\n", "\n+3.125", "7.2e-2\n", "\n1e9", "\t-3.25", " \t-3.25",
        "\t123.99\t", "\n001.0", "-0.0\n", " +.5 ", "&#xA;236.50", "&#9;236.50",
        "&#13;236.50", "2<!--test-->36.50", "&#x20;236.50", "\n 236.50",
        " 236.50\n", "\n236.50\n", "1&#x32;3.5", "&#x31;23.5", "12&#46;5",
        "1&#50;3", "&#49;2", "123&#x2E;45", "&#x2D;12.5",
    )):
        yield create(f"lexical-{i}", [raw])
    for i, tab in enumerate((
        "_x0041_", "t_x0020_t", "_x005F_x0021_", "1_x0024_23", "Jane_x0027_s",
        "_x0030_", "_x5F15_", "fee_x0021_", "_xD83D__xDE00_", "_x0042_!",
    )):
        yield create(f"escaped-tab-{i}", ["37.5"], tab=tab)
    for size in (7, 11, 12, 13, 14, 15, 16, 18, 20, 21, 22, 23, 24, 25, 26, 27, 28,
                 30, 32, 34, 36, 44):
        yield create(f"font-size-{size}", ["1234", "18", "9271.25", "2568.45", "125678.45",
                                         "37387", "256.34"], size=size)
    for i, face in enumerate(("Courier New", "Liberation Sans", "Arial")):
        yield create(f"typeface-{i}", ["125678.45"], face=face)
    for i, width in enumerate(("3", "4.5", "38")):
        layout = f'<sheetFormatPr defaultColWidth="{width}" defaultRowHeight="15"/>'
        yield create(f"width-{i}", ["0", "12345678.25", "1.234567891234"], layout=layout)
    for i, value in enumerate(("123456789", "0.123456789012345", "-1234567.89", "1.23e+307")):
        yield create(f"precision-{i}", [value])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--office", type=Path, required=True)
    parser.add_argument("--cli", type=Path, required=True)
    parser.add_argument("--baseline", type=Path, required=True)
    suite = parser.add_mutually_exclusive_group()
    suite.add_argument("--sweep", action="store_true")
    suite.add_argument("--general", action="store_true")
    parser.add_argument("--jobs", type=int, default=1, choices=range(1, 9))
    parser.add_argument("inputs", nargs="*", type=Path)
    args = parser.parse_args()
    if args.inputs and (args.sweep or args.general):
        parser.error("generated suites do not take workbooks")
    with tempfile.TemporaryDirectory() as name:
        work = Path(name)
        if args.inputs:
            sources = [source.resolve() for path in args.inputs
                       for source in (sorted(path.iterdir()) if path.is_dir() else [path])
                       if source.suffix.lower() in (".xlsx", ".xls", ".xlsb")]
        elif args.general:
            sources = general(work)
        else:
            sources = generated(work, args.sweep)
        pairs = [(source, "ods") for source in sources]
        totals = gate.compare(args.baseline, args.cli, args.office, work, pairs, args.jobs,
                              inspect_ordinary=True)
        assert totals["ordinary"], "no ODS exports, check the reference and candidate features"
        if args.general:
            assert totals["strict"], "the plain decimal control must publish"


if __name__ == "__main__":
    main()
