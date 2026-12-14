"""Print the complete strict worksheet profile in three independent Calc locales.

Run with PyUNO, --baseline, --cli and --office as for test_odf_compatibility.
Positive controls must publish. Negative controls must be refused in both
verification settings, with the existing destination left intact.
"""

import argparse
from itertools import product
from pathlib import Path
import tempfile
from zipfile import ZIP_DEFLATED, ZipFile

if __package__:
    from . import test_odf_compatibility as gate
    from .test_odf_format_conversion import template
else:
    import test_odf_compatibility as gate
    from test_odf_format_conversion import template


NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
FONT = '<font><sz val="11"/><name val="Calibri"/></font>'
XF = 'numFmtId="0" fontId="0" fillId="0" borderId="0"'
FILLS = ('<fill><patternFill patternType="none"/></fill>'
         '<fill><patternFill patternType="gray125"/></fill>')
WIDTH = '<cols><col min="1" max="3" width="12" customWidth="1"/></cols>'


def styles(mode):
    font = FONT
    second = ""
    if mode == "font":
        font += FONT.replace('"11"', '"10"')
        second = '<xf ' + XF.replace('fontId="0"', 'fontId="1"') + ' xfId="0" applyFont="1"/>'
    if mode in ("left", "center", "right"):
        second = (f'<xf {XF} xfId="0" applyAlignment="1">'
                  f'<alignment horizontal="{mode}"/></xf>')
    if mode in ("general", "integer", "decimal"):
        code = {"general": 0, "integer": 1, "decimal": 2}[mode]
        second = ('<xf ' + XF.replace('numFmtId="0"', f'numFmtId="{code}"')
                  + ' xfId="0" applyNumberFormat="1"/>')
    return (f'<styleSheet xmlns="{NS}"><fonts count="{font.count("<font>")}">{font}</fonts>'
            f'<fills count="2">{FILLS}</fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            f'<cellStyleXfs count="1"><xf {XF}/></cellStyleXfs>'
            f'<cellXfs count="{1 + bool(second)}"><xf {XF} xfId="0"/>{second}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>')


def grid(cols, rows, mode, explicit_height=False):
    height = ' ht="18" customHeight="1"' if explicit_height else ""
    style = ' s="1"' if mode else ""
    values = ["0", "-21.25", "1234", "927.5", "12.05", "1234.75", "0.01"]
    if mode == "integer":
        values = ["0", "1234567", "-999999", "1", "1234", "-21"]
    result = []
    for row in range(1, rows + 1):
        cells = []
        for index in range(cols):
            value = values[(row + index) % len(values)]
            col = chr(65 + index)
            cells.append(f'<c r="{col}{row}" t="n"{style}><v>{value}</v></c>')
        result.append(f'<row r="{row}"{height}>{"".join(cells)}</row>')
    return '<sheetData>' + "".join(result) + '</sheetData>'


def books(folder, positive):
    with ZipFile(template(folder)) as book:
        parts = {key: book.read(key).decode() for key in book.namelist()}

    def create(key, body, style, defined="", extra="", alias=""):
        path = folder / (key + ".xlsx")
        names = f'<definedNames>{defined}</definedNames>' if defined else ""
        workbook = parts["xl/workbook.xml"].replace("</workbook>", f"{names}</workbook>")
        members = dict(parts)
        if key == "metadata":
            workbook = workbook.replace("Sheet1", "金額_2")
            relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            body = body.replace('s="1"', 's="0"')
            style = style.replace("<fonts ", '<numFmts count="0"/><fonts ')
            members["docProps/core.xml"] = (
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>')
            members["docProps/app.xml"] = (
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"/>')
            members["xl/sharedStrings.xml"] = f'<sst xmlns="{NS}" count="0" uniqueCount="0"/>'
            members["[Content_Types].xml"] = members["[Content_Types].xml"].replace(
                "</Types>",
                '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
                '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
            members["_rels/.rels"] = members["_rels/.rels"].replace(
                "</Relationships>",
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                f'<Relationship Id="rId3" Type="{relations}/extended-properties" Target="docProps/app.xml"/></Relationships>')
            members["xl/_rels/workbook.xml.rels"] = members["xl/_rels/workbook.xml.rels"].replace(
                "</Relationships>",
                f'<Relationship Id="rId3" Type="{relations}/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
        with ZipFile(path, "w", ZIP_DEFLATED) as out:
            for part, content in members.items():
                if part == "xl/workbook.xml":
                    content = workbook
                if part == "xl/styles.xml":
                    content = style
                if part == "xl/worksheets/sheet1.xml":
                    content = f'<worksheet xmlns="{NS}">{body}</worksheet>'
                if alias and part == "xl/_rels/workbook.xml.rels":
                    part = alias
                out.writestr(part, content)
            if extra:
                out.writestr(extra, '<unknown/>')
        return path

    plain = styles("")
    # Every XF shape with both row heights. A band of explicit column
    # widths must preserve the reference Dimensions refusal.
    for height, mode in product((False, True), ("", "left", "center", "right", "font", "general", "integer")):
        yield create(f"fit-{int(not positive)}-{int(height)}-{mode or 'base'}",
                     ("" if positive else WIDTH) + grid(3, 16, mode, height), styles(mode))
    if positive:
        yield create("name", grid(2, 2, ""), plain, '<definedName name="AB">$AB$2</definedName>')
        yield create("metadata", grid(1, 1, "general"), plain)
        yield create("mixed-fonts",
                     '<sheetData><row r="1"><c r="A1" s="1"><v>0.00010</v></c><c r="B1"><v>-0.0101</v></c></row>'
                     '<row r="2"><c r="A2" s="1"><v>-0.0001</v></c><c r="B2"><v>-888888</v></c></row>'
                     '<row r="3"><c r="A3"><v>-777777</v></c><c r="B3"><v>0012.50</v></c></row></sheetData>',
                     styles("font"))
        yield create("sparse", '<sheetData><row r="16"><c r="C16"><v>9999999</v></c></row></sheetData>',
                     plain)
        return

    yield create("unverified-decimals", grid(3, 3, "decimal"), styles("decimal"))
    data = grid(3, 3, "")
    for i, address in enumerate(("Sheet1!A2:B2", "Sheet1!B2", "Sheet1!$A$1:$C$3")):
        yield create(f"area-{i}", data, plain,
                     f'<definedName name="_xlnm.Print_Area" localSheetId="0">{address}</definedName>')
    yield create("titles", data, plain,
                 '<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$1:$2</definedName>')
    for option in ("", ' applyAlignment="0"', ' applyAlignment="1"'):
        parent = plain.replace(f'<xf {XF}/>', f'<xf {XF}{option}><alignment '
                               'horizontal="right" indent="2"/></xf>')
        yield create("parent-" + (option[-2] if option else "unset"), data, parent)
    for i, (cols, rows) in enumerate(((4, 16), (3, 17), (12, 70), (1, 120))):
        yield create(f"extent-{i}", grid(cols, rows, ""), plain)
    for i, option in enumerate(('<printOptions headings="1"/>', '<pageSetup orientation="landscape"/>',
                                '<headerFooter><oddHeader>printed</oddHeader></headerFooter>',
                                '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
                                '<sheetFormatPr defaultRowHeight="30"/>')):
        yield create(f"print-{i}", data + option if i < 3 else option + data, plain)
    solid = '<fill><patternFill patternType="solid"><fgColor rgb="FF00DD11"/></patternFill></fill>'
    colored = plain.replace('<fills count="2">', '<fills count="3">').replace(FILLS, FILLS + solid)
    for i, xf in enumerate((f'<xf {XF}/>', f'<xf {XF} xfId="0"/>')):
        changed = xf.replace('fillId="0"', 'fillId="2"')
        if i:
            changed = changed.replace('/>', ' applyFill="0"/>')
        yield create(f"background-{i}", data, colored.replace(xf, changed))
    yield create("unknown-row", data.replace('row r="1"', 'row r="1" spans="1:3"'), plain)
    yield create("unknown-part", data, plain, extra="xl/notes.xml")

    # Use the default width here so the width loss cannot mask a broken
    # XML declaration, malformed style record or hidden ZIP member.
    for i, declaration in enumerate(('unknown="1"', 'standalone="maybe"', 'encoding="UTF-8"standalone="no"')):
        yield create(f"declaration-{i}", data, f'<?xml version="1.0" {declaration}?>' + plain)
    for i, separator in enumerate(("", "\f")):
        yield create(f"font-attributes-{i}", data, plain.replace(' fontId=', separator + 'fontId='))
    for i, member in enumerate((
        "xl/worksheets/_rels/sheet1.xml.rels", "xl/worksheets/_rels/sheet1.xml.RELS",
        "xl/worksheets/_rels/sheet2.xml.rels", "xl/worksheets/_rels/Sheet1.xml.rels",
        "xl/_rels/Workbook.xml.RELS", "xl/worksheets/_RELS/sheet1.xml.rels",
    )):
        yield create(f"relationship-{i}", data, plain, extra=member)
    for i, alias in enumerate(("xl/_rels/./workbook.xml.rels", "xl\\_rels\\workbook.xml.rels",
                               "xl/dummy/../_rels/workbook.xml.rels")):
        yield create(f"alias-{i}", data, plain, alias=alias)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("baseline", "cli", "office"):
        parser.add_argument("--" + name, type=Path, required=True)
    args = parser.parse_args()
    for positive in (True, False):
        with tempfile.TemporaryDirectory() as name:
            work = Path(name)
            pairs = [(path, "ods") for path in books(work, positive)]
            totals = gate.compare(args.baseline, args.cli, args.office, work, pairs, 1)
            expected = len(pairs) if positive else 0
            assert totals["strict"] == expected, (totals, expected)


if __name__ == "__main__":
    main()
