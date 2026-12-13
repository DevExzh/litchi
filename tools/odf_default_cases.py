"""Generate small print and protection tests for worksheet and presentation defaults."""

import re
from zipfile import ZIP_DEFLATED, ZipFile

if __package__:
    from . import odf_print_cases as cases, odf_render_profiles as profiles
else:
    import odf_print_cases as cases, odf_render_profiles as profiles


def common_style(path, key, token, name="Parent", chain=1, override="", direct=False):
    with ZipFile(path) as book:
        xml = book.read("content.xml").decode()
    style = cases.style(xml, key)
    data = ""
    if token:
        data = re.search(f'<number:[a-z]+-style style:name="{token}".*?</number:[a-z]+-style>', xml).group()
    parent = style.replace(f'name="{key}"', f'name="{name}"')
    alias = name
    for i in range(chain - 1):
        parent += (f'<style:style style:name="Alias{i}" style:family="table-cell" '
                   f'style:parent-style-name="{alias}"/>')
        alias = f"Alias{i}"
    child = (f'<style:style style:name="{key}" style:family="table-cell" '
             f'style:parent-style-name="{alias}">{override}</style:style>')

    def content(s):
        s = s.replace(style, "" if direct else child).replace(data, "")
        if direct:
            s = s.replace(f'table:style-name="{key}"', f'table:style-name="{alias}"')
        return s

    return cases.modify(path, content, common(data + parent))


def common(style):
    return lambda s: s.replace("<office:styles/>", f"<office:styles>{style}</office:styles>")


def bill(folder, label, **kw):
    return profiles.bill(folder, label, margin="1.5cm", title="Quarter", amount="412", **kw)


def inheritance(folder):
    for i in range(8):
        size = 8 + i % 3
        kw = dict(size=size, width=f"3.{i}cm", height=18 + i,
                  weight=("normal", "bold")[i % 2], emphasis=("normal", "italic")[i // 2 % 2])
        for key, tag, prop in [
            ("cell", "X", f'<style:text-properties fo:font-family="Arial" fo:font-size="{10+i}pt" '
                          'fo:color="#436289"/>'),
            ("row", "Row", f'<style:table-row-properties style:row-height="{21+2*i}pt"/>'),
        ]:
            default = f'<style:default-style style:family="table-{key}">{prop}</style:default-style>'
            cases.modify(bill(folder, f"default-{key}-{i}", **kw),
                         lambda s: s.replace(f' table:style-name="{tag}"', ""), common(default))
        path = common_style(bill(folder, f"column-{i}", **kw), "Money", "Decimal", chain=1 + i % 2)
        cases.replace(path, ' table:style-name="Money"', "")
        cases.replace(path, 'table:style-name="Col"',
                      'table:style-name="Col" table:default-cell-style-name="Parent"')
        for key, token in [("Money", "Decimal"), ("Date", "Day"), ("X", "")]:
            common_style(bill(folder, f"named-{key}-{i}", **kw), key, token,
                         chain=1 + i % 3, direct=i > 4)
            if key != "Date":
                common_style(bill(folder, f"normal-{key}-{i}", **kw), key, token,
                             name="Default", direct=i % 2 == 0)
        align = ("center", "end", "start")[i % 3]
        for label, prop in [
            ("size", f'<style:text-properties fo:font-size="{8+i}pt" fo:font-weight="bold"/>'),
            ("color", f'<style:text-properties fo:color="#00{i}5ff"/>'),
            ("alignment", f'<style:paragraph-properties fo:text-align="{align}"/>'),
        ]:
            common_style(bill(folder, f"override-{label}-{i}", **kw), "Money", "Decimal", override=prop)

        path = profiles.deck(folder, f"master-text-{i}", title="Revenue", points=11+i, outline=False)
        master = ('<style:style style:name="M-title" style:family="presentation">'
                  f'<style:text-properties fo:font-size="{14+i}pt" fo:font-family="Arial" '
                  'fo:color="#293499"/></style:style>')
        cases.modify(path, lambda s: s.replace('presentation:style-name="Box"',
                                              'presentation:style-name="M-title"')
                     .replace(' text:style-name="F"', ""), common(master))
        path = profiles.deck(folder, f"layout-{i}", title="Operations", visible_text=False, points=10+i)
        role = ("title", "subtitle", "outline", "graphic")[i % 4]
        bounds = f'svg:x="{i+1}cm" svg:y="2cm" svg:width="12cm" svg:height="3cm"'
        layout = ('<style:presentation-page-layout style:name="TitlePage">'
                  f'<presentation:placeholder presentation:object="{role}" {bounds}/>'
                  '</style:presentation-page-layout>')
        shape = (f'<draw:frame presentation:class="{role}" presentation:placeholder="true" '
                 f'{bounds}><draw:text-box/></draw:frame>')
        cases.modify(path, lambda s: s.replace('<draw:page draw:master',
                     '<draw:page presentation:presentation-page-layout-name="TitlePage" draw:master')
                     .replace('</draw:page>', shape + '</draw:page>'), common(layout))
    for name in ("Default", "Parent"):
        for i in range(2):
            path = profiles.bill(folder, f"date-{name}{i}", margin="1.5cm", title="Quarter",
                                 amount="45658", width="3.5cm")
            common_style(path, "Date", "Day", name=name, direct=i == 0)
    return sorted(folder.glob("*.od[ps]"))


def inert(folder):
    yield bill(folder, "original")
    number = ('<number:number-style style:name="Spare"><number:number '
              'number:min-integer-digits="2"/></number:number-style>')
    extra = {
        "master": ('<style:page-layout style:name="Spare"><style:page-layout-properties '
                   'fo:page-width="18cm" fo:page-height="24cm" fo:margin="2cm"/></style:page-layout>'),
        "number": number,
        "dormant": ('<style:style style:name="Unused" style:family="table-cell" '
                    'style:data-style-name="Spare"/>' + number),
        "body": ('<style:style style:family="paragraph" style:name="Col">'
                 '<style:text-properties fo:font-weight="bold"/></style:style>'),
        "extrastyle": '<style:style style:family="chart" style:name="Spare"/>',
    }
    for label, name in [("row", "Row"), ("paper", "Paper"), ("tab", "April")]:
        extra[label] = (f'<style:style style:family="table-cell" style:name="{name}">'
                        '<style:table-cell-properties fo:background-color="#aaffcc"/></style:style>')
    for key, declaration in extra.items():
        def insert(xml):
            end = "</office:automatic-styles>"
            return xml.replace(end, declaration + end)
        part = "common" if key == "master" else "content"
        yield cases.modify(bill(folder, key), **{part: insert})


def protection_inputs(folder, base):
    def xf(lock, apply="1", hidden=False, named=False):
        ref = "" if named else ' xfId="0"'
        applied = "" if apply is None else f' applyProtection="{apply}"'
        flags = "" if lock is None else f'<protection locked="{lock}" hidden="{int(hidden)}"/>'
        return f'<xf numFmtId="0" fontId="0" fillId="0" borderId="0"{ref}{applied}>{flags}</xf>'

    def make(name, parent="1", default="1", apply="1", columns=True, rows=True, small=False):
        path = folder / (name + ".xlsx")
        normal = xf(parent, named=True)
        cells = [xf(default), xf("0", apply), xf("1", apply)]
        if not small:
            cells += [xf("0", apply, True), xf(None, None)]
        formats = (f'<cellStyleXfs count="1">{normal}</cellStyleXfs>'
                   f'<cellXfs count="{len(cells)}">{"".join(cells)}</cellXfs>')
        with ZipFile(base) as old, ZipFile(path, "w", ZIP_DEFLATED) as out:
            for part in old.namelist():
                data = old.read(part)
                if part == "xl/styles.xml":
                    data = re.sub("<cellStyleXfs.*?</cellXfs>", formats, data.decode())
                if part == "xl/worksheets/sheet1.xml":
                    xml = data.decode().split("<dimension")[0]
                    if small:
                        xml += ('<dimension ref="A1:D2"/><sheetData><row r="1"><c r="A1"><v>10</v></c>'
                                '<c r="B1" s="0"><v>11</v></c><c r="C1" s="1"><v>12</v></c>'
                                '<c r="D1" s="2"><v>13</v></c></row><row r="2"><c r="B2" s="0"/>'
                                '<c r="C2" s="1"/><c r="D2" s="2"/></row></sheetData>'
                                '<sheetProtection sheet="1"/></worksheet>')
                    else:
                        xml += '<dimension ref="A1:E7"/><sheetFormatPr defaultRowHeight="15"/>'
                        if columns:
                            xml += "<cols>" + "".join(
                                f'<col min="{i}" max="{i}" width="12" style="{i}" customWidth="1"/>'
                                for i in range(1, 5)) + "</cols>"
                        xml += "<sheetData>"
                        for i, style in enumerate([None, 0, 1, 2, 3, 4, "blank"], 1):
                            row_style = [1, 1, 2, 1, 2, 3, 1][i-1]
                            ref = f' s="{row_style}" customFormat="1"' if rows and i > 1 else ""
                            xml += f'<row r="{i}"{ref}>'
                            if style != "blank":
                                attr = "" if style is None else f' s="{style}"'
                                for j, col in enumerate("ABCDE"):
                                    xml += f'<c r="{col}{i}"{attr}><f>2+{j}</f><v>{2+j}</v></c>'
                            xml += "</row>"
                        xml += '</sheetData><sheetProtection sheet="1" objects="1" scenarios="1"/></worksheet>'
                    data = xml
                out.writestr(part, data)
        return path

    for parent in "10":
        for default in ("0", "1", None):
            yield make(f'normal{parent}-cell{default or "implicit"}', parent, default, small=True)
    for i, options in enumerate([
            {}, dict(columns=False), dict(rows=False), dict(rows=False, columns=False),
            dict(apply="0"), dict(apply=None), dict(default="0"), dict(parent="0", default=None),
            dict(default="0", parent="0", columns=False, rows=False),
            dict(parent="0", apply="0", columns=False, rows=False)]):
        yield make(f"protect{i}", **options)


def populated_inputs(folder, template):
    """Auto-sized source rows containing text, at and around page boundaries."""
    def make(name, points, height, count):
        path = folder / (name + ".xlsx")
        with ZipFile(template) as old, ZipFile(path, "w", ZIP_DEFLATED) as out:
            for part in old.namelist():
                data = old.read(part)
                if part == "xl/worksheets/sheet1.xml":
                    xml = data.decode()
                    original = re.search(r"<row\b.*?</row>", xml).group()
                    row = original.replace('ht="15.75"', f'ht="{height}"') if points else original
                    rows = "".join(row.replace('r="1"', f'r="{i}"').replace('r="A1"', f'r="A{i}"')
                                   for i in range(1, count+1))
                    xml = xml.replace(original, rows).replace('dimension ref="A1"',
                                                              f'dimension ref="A1:A{count}"')
                    data = re.sub('<sheetProtection [^>]+/>', '', xml)
                if part == "xl/styles.xml" and points:
                    data = data.decode().replace('<sz val="11"/>', f'<sz val="{points}"/>', 1)
                if part == "xl/sharedStrings.xml":
                    data = data.decode().replace('count="1"', f'count="{count}"')
                    if points:
                        data = re.sub('<si>.*?</si>', '<si><t>Business totals</t></si>', data)
                    else:
                        data = data.replace('The password of this Sheet is: ', 'Business totals for ').replace('pwd', 'Tue')
                out.writestr(part, data)
        return path

    for points in (0, 10, 11, 12, 13, 14, 16, 18, 20, 22, 24):
        yield make(f"font{points}", points, 15.75, 62)
    for points, metric in [(0, 552), (12, 529), (13, 556), (14, 612), (16, 695), (18, 778), (20, 863)]:
        height = round(metric*72*20/2540)/20
        middle = round(725/height)
        for count in range(middle-2, middle+3):
            yield make(f"filled-{points}-{count}", points, height, count)


def explicit(folder):
    """Repeat the inert-style controls with a stated Normal font and fixed formats."""
    default = ('<style:style style:name="Default" style:family="table-cell">'
               '<style:table-cell-properties style:vertical-align="bottom"/>'
               '<style:paragraph-properties fo:text-align="start"/>'
               '<style:text-properties fo:font-family="Arial" fo:font-size="10pt" '
               'fo:font-style="normal" fo:font-weight="normal" fo:color="#000000"/></style:style>')
    for path in inert(folder):
        yield cases.modify(path, lambda s: s.replace('decimal-places="2"', 'decimal-places="0"'),
                           common(default))


def inactive_parents(folder, controls):
    """Keep the stored Normal protection declaration but disable its applicability."""
    for source in controls:
        if not source.stem.startswith("normal"):
            continue
        path = folder / (source.stem + "-parent-inactive.xlsx")
        with ZipFile(source) as old, ZipFile(path, "w", ZIP_DEFLATED) as out:
            for part in old.namelist():
                data = old.read(part)
                if part == "xl/styles.xml":
                    parent, local = data.split(b"<cellXfs", 1)
                    assert b'applyProtection="1"' in parent
                    data = parent.replace(b'applyProtection="1"', b'applyProtection="0"') + b"<cellXfs" + local
                out.writestr(part, data)
        yield path


def identifier_workbook(base, folder):
    """Exercise the display masks from the strict export controls in a single column."""
    from pathlib import Path

    root = Path(__file__).resolve().parents[1]
    table = root / "crates/litchi-convert/tests/goldens/strict_export_hashes.tsv"
    masks = []
    for line in table.read_text().splitlines()[1:]:
        kind, value, code, *_ = line.split("\t")
        if kind in ("identifier", "simple", "default_height"):
            masks.append((value, "" if kind == "default_height" else code))
    assert len(masks) == 77
    return formatted_workbook(base, folder / "identifiers.xlsx", masks), masks


def formatted_workbook(base, path, masks):
    """One row per (numeric value, display mask), with a single wide column."""
    from xml.sax.saxutils import quoteattr

    ids = {code: i + 164 for i, code in enumerate(dict.fromkeys(c for _, c in masks if c))}
    fields = "".join(f'<numFmt numFmtId="{index}" formatCode={quoteattr(code)}/>'
                     for code, index in ids.items())
    xfs = "".join(f'<xf numFmtId="{ids.get(code, 0)}" fontId="0" fillId="0" '
                  'borderId="0" xfId="0" applyNumberFormat="1"/>' for _, code in masks)
    rows = "".join(f'<row r="{n}"><c r="A{n}" s="{n}"><v>{value}</v></c></row>'
                   for n, (value, _) in enumerate(masks, 1))
    namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    styles = (f'<styleSheet xmlns="{namespace}"><numFmts count="{len(ids)}">{fields}</numFmts>'
              '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
              '<fills count="2"><fill><patternFill patternType="none"/></fill>'
              '<fill><patternFill patternType="gray125"/></fill></fills>'
              '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
              '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
              f'<cellXfs count="{len(masks)+1}"><xf numFmtId="0" fontId="0" fillId="0" '
              f'borderId="0" xfId="0"/>{xfs}</cellXfs>'
              '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
              '</styleSheet>')
    sheet = (f'<worksheet xmlns="{namespace}"><cols>'
             '<col min="1" max="1" width="36" customWidth="1"/></cols>'
             f'<sheetData>{rows}</sheetData></worksheet>')
    with ZipFile(base) as old, ZipFile(path, "w", ZIP_DEFLATED) as out:
        changes = {"xl/styles.xml": styles, "xl/worksheets/sheet1.xml": sheet}
        for part in old.namelist():
            out.writestr(part, changes[part] if part in changes else old.read(part))
    return path
