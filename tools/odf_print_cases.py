"""Generate small variations of the Calc and Impress print controls.

The generated inputs use the production conversion entry points. No producer,
network access or checked-in office packages are needed to make the variations.
"""

import io
import re
import shutil
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED


if __package__:
    from . import odf_render_profiles as profiles, odf_render_samples as odf
else:
    import odf_render_profiles as profiles, odf_render_samples as odf


def modify(path, content=None, common=None, settings=None, picture=None):
    with ZipFile(path) as src:
        parts = {n: src.read(n) for n in src.namelist()}
    for part, change in [("content.xml", content), ("styles.xml", common)]:
        if change:
            parts[part] = change(parts[part].decode())
    if settings:
        parts["settings.xml"] = odf.document("settings", f"<office:settings>{settings}</office:settings>")
        entry = ('<manifest:file-entry manifest:full-path="settings.xml" '
                 'manifest:media-type="text/xml"/>')
        parts["META-INF/manifest.xml"] = parts["META-INF/manifest.xml"].decode().replace(
            "</manifest:manifest>", entry + "</manifest:manifest>")
    if picture:
        parts["Pictures/image.png"] = picture
    with ZipFile(path, "w") as output:
        for name, payload in parts.items():
            output.writestr(name, payload, ZIP_STORED if name == "mimetype" else ZIP_DEFLATED)
    return path


def replace(path, old, new, count=-1):
    return modify(path, lambda xml: xml.replace(old, new, count))


def book(folder, name, **options):
    defaults = dict(margin="1.5cm", title="West 27", amount="732")
    return profiles.bill(folder, name, **(defaults | options))


def slides(folder, name, **options):
    defaults = dict(title="Sales Strategy", text="Q2 forecast", points=14,
                    notes=profiles.note_frame())
    return profiles.deck(folder, name, **(defaults | options))


def style(xml, key):
    return re.search(f'<style:style style:name="{key}".+?</style:style>', xml).group()


def inherit(path, key, token, common):
    with ZipFile(path) as src:
        xml = src.read("content.xml").decode()
    node = style(xml, key)
    data = f'style:data-style-name="{token}"'
    if common:
        number = re.search(f'<number:[a-z]+-style style:name="{token}".*?</number:[a-z]+-style>', xml).group()
        parent = node.replace(f'name="{key}"', 'name="Parent"')
        child = (f'<style:style style:family="table-cell" style:name="{key}" '
                 'style:parent-style-name="Parent"/>')
        modify(path, lambda s: s.replace(node, child).replace(number, ""),
               lambda s: s.replace("<office:styles/>", f"<office:styles>{number}{parent}</office:styles>"))
    else:
        parent = f'<style:style style:name="Parent" style:family="table-cell" {data}/>'
        replace(path, node, parent + node.replace(data, 'style:parent-style-name="Parent"'))


def freeze(axis):
    return ('<config:config-item-set config:name="ooo:view-settings" '
            'xmlns:ooo="http://openoffice.org/2004/office" '
            'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">'
            '<config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>'
            '<config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="April">'
            f'<config:config-item config:name="{axis}SplitMode" config:type="short">2</config:config-item>'
            f'<config:config-item config:name="{axis}SplitPosition" config:type="int">1</config:config-item>'
            '</config:config-item-map-entry></config:config-item-map-named></config:config-item-map-entry>'
            '</config:config-item-map-indexed></config:config-item-set>')


def style_cases(folder):
    for i, (align, vertical) in enumerate([("start", "top"), ("end", "bottom"), ("center", "middle")]):
        options = dict(alignment=align, vertical=vertical, hidden=i > 0)
        book(folder, f"explicit{i}", **options)
        for key, token, suffix in [("Money", "Decimal", ""), ("Date", "Day", "Date")]:
            inherit(book(folder, f"inherit{suffix}{i}", **options), key, token, False)
            inherit(book(folder, f"common{key}{align}", alignment=align), key, token, True)
        unused = ('<style:style style:family="table-cell" style:name="Unused">'
                  '<style:table-cell-properties fo:background-color="#00cc44"/></style:style>')
        closing = "</office:automatic-styles>"
        replace(book(folder, f"unused{i}", **options), closing, unused + closing)
        for kind, key in [("row", "Row"), ("column", "Col")]:
            decl = f'table:style-name="{key}"'
            path = book(folder, f"{kind}Style{i}", **options)
            replace(path, decl, decl + ' table:default-cell-style-name="Money"')
            replace(path, ' table:style-name="Money"', "")
        cols = '<table:table-column table:style-name="Col" table:number-columns-repeated="4"/>'
        for mask in (1, 2, 3, 4, 8, 10):
            alt = "".join('<table:table-column table:style-name="Col"'
                          + (' table:visibility="collapse"' if mask & (1 << j) else "") + "/>"
                          for j in range(4))
            replace(book(folder, f"merge{i}-hide{mask}", **options), cols, alt)
        for k in (3, 4):
            path = book(folder, f"merge{i}-span{k}", second=True, **options)
            replace(path, 'spanned="2"', f'spanned="{k}"')
            replace(path, odf.COVER, odf.COVER * (k - 1))
        for n in (1, 3):
            replace(book(folder, f"repeat{i}-{n}", **options), 'table:style-name="Row">',
                    f'table:style-name="Row" table:number-rows-repeated="{n}">', 1)
        for axis in ("Horizontal", "Vertical"):
            modify(book(folder, f"freeze{i}-{axis}", second=True, **options), settings=freeze(axis))
        replace(book(folder, f"cross{i}", second=True, **options), "[.A2]+[.B2]", "[May.A2]+[.B2]", 1)


def numeric_cases(folder):
    widths = ["1", "1.01", "1.52", "2.05", "2.54", "2.99", "3.01", "3.02", "3.05",
              "3.13", "3.14", "3.17", "3.38", "3.63", "3.99", "4"]
    for i, width in enumerate(widths):
        book(folder, f"width{i}", width=width + "cm", size=10 if i >= 6 else 16, title="Summary",
             weight="bold", emphasis="italic", amount="999999999")
    for i, count in enumerate([11, 14, 16, 18, 20, 25, 31, 40]):
        book(folder, f"clip{i}", title="W" * count, width="3cm", font="Arial", size=10,
             amount="-999999999", weight="bold", emphasis="italic")
    for i, v in enumerate([".5", "-0.25", "0.000000001", "987654321.25", "-99999999.99",
                           "0.1", "-0", "-0.00001"]):
        replace(book(folder, f"number{i}", height=20), 'office:value="732"', f'office:value="{v}"')
    for color in ("#000000", "#ffffff", "#FF0000", "#ff0000", "#123456", ""):
        path = book(folder, "color" + color[1:], color=color or "#000000")
        if not color:
            replace(path, ' fo:color="#000000"', "")
    for i, title in enumerate(["TRUE", "1.20", "---", "2026-12-31", "35.712", "FALSE", "1.2E-11"]):
        book(folder, f"literal{i}", title=title, hidden=True, second=True)
    for address in ("A2", "A02", "A002"):
        replace(book(folder, "single" + address), "[.A2]+[.B2]", f"[.{address}]")
    for i, date in enumerate(["1901-01-01", "9999-12-31", "2000-02-29", "1904-01-01"]):
        book(folder, f"date{i}", date=date, amount="1")
    for tag in ("A", "Sheet1", "Summary", "History", "history", "XFD1048576", "Print-Area", "Page1"):
        replace(book(folder, "sheet" + tag, second=True), 'table:name="April"', f'table:name="{tag}"')
    for label in ["Salary and bonus expense FY 2026", "International account statements",
                  "Cumulative estimated payments", "Sales Strategy 2026 - Consolidated",
                  "Net operating income before taxes", "Budget commitments for December"]:
        book(folder, "title" + label[:3], title=label)


def row(cells):
    return '<table:table-row table:style-name="Row">' + cells + "</table:table-row>"


def number(v):
    return odf.value(v, ' table:style-name="Money"')


def operation(expression):
    return odf.formula(expression, 0).replace("<table:table-cell ",
                                             '<table:table-cell table:style-name="Money" ')


def grid(path, body):
    return modify(path, lambda xml: re.sub("<table:table-row .*?</table:table>",
                                           body + "</table:table>", xml))


def prune(xml):
    for key, token in (("Money", "Decimal"), ("Date", "Day"), ("X", None)):
        if f'table:style-name="{key}"' not in xml:
            xml = xml.replace(style(xml, key), "")
            if token:
                pattern = f'<number:[a-z]+-style style:name="{token}".*?</number:[a-z]+-style>'
                xml = re.sub(pattern, "", xml)
    return xml


def grid_cases(folder):
    for i in range(3):
        grid(book(folder, f"empty{i}"), row(odf.EMPTY * (i + 1)))
    for i in range(0, 35, 2):
        lines = []
        for power in range(2, 8):
            for sign in (1, -1):
                n = len(lines) + 1
                lines.append(row(number(999999999 * sign) + number(10**power)
                                 + operation(f"[.A{n}]*[.B{n}]")))
        grid(book(folder, f"product{i}", width=f"3.{i:02d}cm"), "".join(lines))
    for i in range(0, 36, 3):
        lines = [row(odf.text("West Office Plan " + "X" * k, odf.STYLE
                             + ' table:number-columns-spanned="2"') + odf.COVER
                     + odf.text("R", odf.STYLE)) for k in range(20)]
        grid(book(folder, f"long{i}", width=f"3.{i:02d}cm"), "".join(lines))
    for i in range(1, 10):
        lines = [row(number(10**n) + operation(f"[.A{n}]*[.A{n}]")
                     + operation(f"[.B{n}]*[.B{n}]")) for n in range(1, 8)]
        grid(book(folder, f"tight{i}", width=f"1.{i}cm", height=12 + i, size=7 + i,
                  vertical=("bottom", "middle", "top")[i % 3]), "".join(lines))
    for i in range(8):
        grid(book(folder, f"shift{i}", height=18 + i),
             "".join(row(odf.text("Sales", odf.STYLE) + number(k)) for k in range(20)))
    for src in list(folder.glob("*.ods")):
        if re.match("(product|long|tight|shift)", src.stem):
            modify(shutil.copyfile(src, folder / ("grid" + src.name)), prune)
    for i in range(0, 36, 3):
        path = shutil.copyfile(folder / f"gridlong{i}.ods", folder / f"summary{i}.ods")
        replace(path, "Plan </text:p>", "Plan</text:p>")
    for label, a, b, cache, width in [
        ("multiply", 999999999, 10000, 0, "3.12"),
        ("accurate", 999999999, 10000, 9999999990000, "3.12"),
        ("small", 10000, 10000, 100000000, "3.12"),
        *((f"thin{i}", 100000000 + i, 10000, 0, str(3.07 + i * 0.01)) for i in range(6)),
    ]:
        path = shutil.copyfile(folder / "gridproduct12.ods", folder / (label + ".ods"))
        grid(path, row(number(a) + number(b) + operation("[.A1]*[.B1]").replace(
            'value="0"', f'value="{cache}"')))
        replace(path, "3.12cm", width + "cm")
    grid(shutil.copyfile(folder / "gridproduct12.ods", folder / "negative-zero.ods"),
         row(number("-0")))

    def prior(xml):
        cells = re.findall("<table:table-row .*?</table:table-row>", xml)[1]
        extra = cells.replace("[.A2]+[.B2]", "[.C2]-[.A2]").replace('office:value="740"', 'office:value="8"')
        return xml.replace(cells, cells + extra)

    for i, align in enumerate(["start", "center", "end"]):
        modify(book(folder, f"refPrior{i}", hidden=True, second=True, alignment=align), prior)


def slide_cases(folder):
    from PIL import Image

    for i, points in enumerate((10, 12, 14, 18)):
        options = dict(points=points, picture=True, end=bool(i % 2))
        slides(folder, f"full{i}", **options)
        slides(folder, f"list{i}", bullet=True, **options)
        modify(slides(folder, f"group{i}", **options),
               lambda s: re.sub("(<draw:custom-shape.*?</draw:custom-shape>)",
                                r"<draw:g>\1</draw:g>", s))
        base = 'style:name="Box" style:family="presentation"'
        parent = ('<office:styles><style:style style:name="Parent" style:family="presentation">'
                  '<style:graphic-properties draw:fill="solid" draw:fill-color="#bf6206"/>'
                  '</style:style></office:styles>')
        modify(slides(folder, f"parent{i}", **options),
               lambda s: s.replace(base, base + ' style:parent-style-name="Parent"'),
               lambda s: s.replace("<office:styles/>", parent))
        layout = 'style:page-layout-name="L"'
        footer = odf.frame("<draw:text-box><text:p>Footer</text:p></draw:text-box>")
        modify(slides(folder, f"master{i}", **options),
               common=lambda s: s.replace(layout + "/>", layout + ">" + footer + "</style:master-page>"))
        role = 'presentation:class="outline"'
        replace(slides(folder, f"placeholder{i}", **options), role, role + ' presentation:placeholder="true"')
        for j, pos in enumerate(["0", "0.254", "0.508", "1.524", "4.318", "10.16", "12.7"]):
            path = slides(folder, f"pos{i}-{j}", **options, position=pos + "cm")
            replace(path, 'svg:x="2cm"', f'svg:x="{0.11*j+0.01:.2f}cm"')
            replace(path, 'svg:width="6cm"', 'svg:width="6.003cm"')
        for j, (x, y, w, h) in enumerate([(0, 0, 0.1, 0.1), (1.249, 2.023, 4.237, 2.555),
                                         (0, 0, 25, 15.75)]):
            replace(slides(folder, f"png{i}-{j}", **options),
                    'svg:x="12cm" svg:y="11cm" svg:width="4cm" svg:height="3cm"',
                    f'svg:x="{x}cm" svg:y="{y}cm" svg:width="{w}cm" svg:height="{h}cm"')
        buf = io.BytesIO()
        image = Image.new("RGBA", (97 + i * 14, 30 + i * 16))
        image.putdata([(j * 71 % 256, 30, j * 7 % 256, 20 + j % 235)
                       for j in range(image.width * image.height)])
        image.save(buf, format="PNG")
        modify(slides(folder, f"alpha{i}", picture=True, shape=None, end=True), picture=buf.getvalue())
    for i, title in enumerate(["Slide", "Slide One", "Slide 1", "Slide1", "Page",
                               "Summary", "slide", "Sales", "Sales Overview"]):
        note = profiles.note_frame().replace("Details", "Speakers and venue")
        slides(folder, f"heading{i}", title=title, notes=note, shape=None)
    for i, ink in enumerate(["#ffffff", "#000000", "#FF0000", "#00ff00", "#aaaaaa"]):
        slides(folder, f"ink{i}", foreground=ink, background="#ededed", points=10 + i % 2 * 2, picture=True)


def position_cases(folder):
    sizes = [("28cm", "15.75cm"), ("28cm", "21cm"), ("25.4cm", "19.05cm"), ("33.867cm", "19.05cm")]
    for i, points in enumerate((10, 12, 14, 18)):
        options = dict(points=points, shape=None, notes="")
        height = (0.504, 0.576, 0.648, 0.792)[i]
        for j, (x, y) in enumerate([(0, 0), (2.4, 1.524), (1.905, 4.318)]):
            path = slides(folder, f"flat{i}-{j}", **options, position=f"{y}cm", outline=False)
            replace(path, f'svg:x="2cm" svg:y="{y}cm" svg:width="18cm" svg:height="3cm"',
                    f'svg:x="{x}cm" svg:y="{y}cm" svg:width="18cm" svg:height="{height}cm"')
        for j in range(4):
            path = slides(folder, f"cover{i}-{j}", **options, outline=False, picture=True)
            y = 2.54 + (points + 1 + j) * 2.54 / 72
            replace(path, 'svg:x="12cm" svg:y="11cm" svg:width="4cm"',
                    f'svg:x="2cm" svg:y="{y:.3f}cm" svg:width="12cm"')
            number = j * 4 + i + 1
            slides(folder, f"page{number}", title=f"Page{number}", **options, outline=False,
                   page_size=sizes[j])
            path = slides(folder, f"outline{i}-{j}", title="Next", **options, picture=True)
            with ZipFile(path) as src:
                frames = re.findall("<draw:frame .*?</draw:frame>", src.read("content.xml").decode())
            title, body, image = frames
            image = image.replace('x="12cm"', 'x="1.905cm"').replace('y="11cm"', 'y="2.54cm"')
            order = (image + body + title, body + image + title, body + title + image, title + image + body)
            replace(path, "".join(frames), order[j])
        for label in ["Slide2", "page1", "page2", "Slide1", "Home", "Page2"]:
            path = slides(folder, f"noTitle{i}{label}", title=label, **options, end=True)
            modify(path, lambda s: re.sub('<draw:frame presentation:class="title".*?</draw:frame>',
                                          "", s, count=1))


def generate(folder):
    folder.mkdir(exist_ok=True)
    style_cases(folder)
    numeric_cases(folder)
    grid_cases(folder)
    slide_cases(folder)
    position_cases(folder)
    return sorted(folder.glob("*.od[ps]"))


def height_inputs(base, folder):
    """Vary height independently of typographic descent on property-only rows."""
    for label, attrs in [("height", ""), ("missing", 'x14ac:dyDescent="0.25"'),
                         ("false", 'x14ac:dyDescent="0.25" customHeight="0"'),
                         ("explicit", 'x14ac:dyDescent="0.25" customHeight="1"')]:
        for height, end in [(5.25, 2), (45, 2), (45, 23)]:
            name = label + ("-gap" if end == 23 else f"-{height}")
            path = folder / (name + ".xlsx")
            with ZipFile(base) as src, ZipFile(path, "w", ZIP_DEFLATED) as out:
                for key in src.namelist():
                    data = src.read(key)
                    if key == "xl/worksheets/sheet1.xml":
                        root = data.decode().split("<dimension")[0].replace(
                            "<worksheet ", '<worksheet xmlns:mc="http://schemas.openxmlformats.org/'
                            'markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/'
                            'office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac" ')
                        rows = ['<row r="1"><c r="A1" t="s"><v>0</v></c></row>'] if end == 23 else []
                        rows.extend(f'<row r="{i}" ht="{height}" {attrs}/>'
                                    for i in range(len(rows) + 1, end))
                        rows.append(f'<row r="{end}"><c r="A{end}" t="s"><v>0</v></c></row>')
                        data = (root + f'<dimension ref="A1:A{end}"/><sheetFormatPr defaultRowHeight="15"/>'
                                + "<sheetData>" + "".join(rows) + "</sheetData></worksheet>")
                    out.writestr(key, data)
            yield path
