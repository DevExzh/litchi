"""Small generated inputs for the paired Calc and Impress rendering tests."""

from pathlib import Path
import struct
from xml.sax.saxutils import quoteattr
from zipfile import ZIP_DEFLATED, ZipFile
import zlib


NAMESPACES = {
    "office": "office", "style": "style", "text": "text", "table": "table",
    "number": "datastyle", "fo": "xsl-fo-compatible", "draw": "drawing",
    "svg": "svg-compatible", "presentation": "presentation", "chart": "chart",
}
NS = " ".join(f'xmlns:{name}="urn:oasis:names:tc:opendocument:xmlns:{ns}:1.0"'
              for name, ns in NAMESPACES.items())
NS += (' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"'
       ' xmlns:xlink="http://www.w3.org/1999/xlink"')
MASTER = (
    '<office:automatic-styles><style:page-layout style:name="L">'
    '<style:page-layout-properties fo:page-width="25cm" fo:page-height="18cm"/>'
    '</style:page-layout></office:automatic-styles><office:master-styles>'
    '<style:master-page style:name="M" style:page-layout-name="L"/>'
    '</office:master-styles>'
)
EMPTY = '<table:table-cell/>'
COVER = '<table:covered-table-cell/>'
STYLE = ' table:style-name="X"'


def document(root, content):
    return (f'<office:document-{root} {NS} office:version="1.3">{content}'
            f'</office:document-{root}>')


def package(path: Path, body, styles="", media=None, *, master=None):
    kind = "spreadsheet" if path.suffix == ".ods" else "presentation"
    mime = "application/vnd.oasis.opendocument." + kind
    if master is None:
        master = MASTER if kind == "presentation" else ""
    parts = {
        "content.xml": document("content", f'<office:automatic-styles>{styles}'
                                f'</office:automatic-styles><office:body><office:{kind}>'
                                f'{body}</office:{kind}></office:body>'),
        "styles.xml": document("styles", "<office:styles/>" + master),
    }
    types = {"/": mime, "content.xml": "text/xml", "styles.xml": "text/xml"}
    if media:
        if media[0].endswith(".png"):
            types[media[0]] = "image/png"
        else:
            types["Object 1/"] = "application/vnd.oasis.opendocument.chart"
            types[media[0]] = "text/xml"
        parts[media[0]] = media[1]
    manifest = "".join(
        f'<manifest:file-entry manifest:full-path="{name}" manifest:media-type="{value}"/>'
        for name, value in types.items())
    parts["META-INF/manifest.xml"] = (
        '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"'
        f' manifest:version="1.3">{manifest}</manifest:manifest>')
    with ZipFile(path, "w") as archive:
        archive.writestr("mimetype", mime)
        for name, payload in parts.items():
            archive.writestr(name, payload, compress_type=ZIP_DEFLATED)
    return path


def value(number, attrs=""):
    return f'<table:table-cell office:value-type="float" office:value="{number}"{attrs}/>'


def text(content, attrs=""):
    return (f'<table:table-cell office:value-type="string"{attrs}>'
            f'<text:p>{content}</text:p></table:table-cell>')


def formula(expression, cache=1):
    return (f'<table:table-cell table:formula={quoteattr("of:=" + expression)} '
            f'office:value-type="float" office:value="{cache}"/>')


def default(style):
    return f' table:default-cell-style-name="{style}"' if style else ""


def row(cells, style="", repeat=1, hidden=False):
    attrs = default(style)
    if repeat > 1:
        attrs += f' table:number-rows-repeated="{repeat}"'
    if hidden:
        attrs += ' table:visibility="collapse"'
    return f'<table:table-row{attrs}>{cells}</table:table-row>'


def cols(count=3, style="", hidden=False):
    visibility = ' table:visibility="collapse"' if hidden else ""
    return (f'<table:table-column table:number-columns-repeated="{count}"'
            f'{default(style)}{visibility}/>')


def sheet(rows, name="S", columns=cols(), attrs=""):
    title = f' table:name="{name}"' if name else ""
    return f'<table:table{title}{attrs}>{columns}{rows}</table:table>'


def page(body, name="Home", attrs=""):
    return f'<draw:page draw:master-page-name="M" draw:name="{name}"{attrs}>{body}</draw:page>'


def frame(body, width=5, height=2):
    return (f'<draw:frame svg:x="2cm" svg:y="2cm" svg:width="{width}cm" '
            f'svg:height="{height}cm">{body}</draw:frame>')


def box(content):
    return f'<draw:text-box><text:p>{content}</text:p></draw:text-box>'


def cell_style(key, props="", data=""):
    attrs = f' style:data-style-name="{data}"' if data else ""
    prop = f'<style:table-cell-properties {props}/>' if props else ""
    return f'<style:style style:name="{key}" style:family="table-cell"{attrs}>{prop}</style:style>'


def number_style(key, kind, tokens):
    return f'<number:{kind}-style style:name="{key}">{tokens}</number:{kind}-style>'


def font_style(family, size, name="X"):
    return (f'<style:style style:name="{name}" style:family="{family}">'
            f'<style:text-properties fo:font-size="{size}pt"/></style:style>')


def accepted(folder):
    """Each profile must pass strict conversion and match actual page rasters."""
    for count in [1, 3]:
        grid = sheet(row(EMPTY, repeat=count, hidden=True), columns=cols(count, hidden=True))
        yield package(folder / f"hidden-{count}.ods", grid), ("xls", "xlsx", "xlsb")
    pair = "".join(sheet(row(EMPTY, hidden=True), key, cols(2, hidden=True))
                   for key in ("East", "West"))
    yield package(folder / "two-sheets.ods", pair), ("xls", "xlsx", "xlsb")
    for color in ["2255aa", "ce6718", "ffffff"]:
        styles = ('<style:style style:name="PageColor" style:family="drawing-page">'
                  '<style:drawing-page-properties draw:fill="solid" '
                  f'draw:fill-color="#{color}"/></style:style>')
        yield package(folder / f"solid-{color}.odp", page("", attrs=' draw:style-name="PageColor"'),
                      styles), ("pptx",)


    pages = "".join(page("", name, ' draw:style-name="PageColor"')
                    for name in ("Intro", "Summary"))
    yield package(folder / "two-slides.odp", pages, styles), ("pptx",)


def png_sample():
    def chunk(name, data):
        return struct.pack(">I", len(data)) + name + data + struct.pack(">I", zlib.crc32(name + data))

    png = (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
           + chunk(b"IDAT", zlib.compress(b"\x00\xff\x00\x00")) + chunk(b"IEND", b""))
    return png


def controls(folder):
    """Each pair must differ in the semantic digest even if it prints identically."""
    def pair(name, *variants):
        return tuple(package(folder / f"{name[:-4]}{i}{name[-4:]}", *variant)
                     for i, variant in enumerate(variants))

    for name, variants in [
        ("sname", [(sheet(row(text("Hello")), label),) for label in (" ", "  ")]),
        ("col", [(sheet(row(value(1)), columns=cols(4) + cols(1, hidden=hidden)),)
                 for hidden in (False, True)]),
        ("row", [(sheet(row(value(1)) + row(EMPTY, hidden=hidden)),) for hidden in (False, True)]),
        ("sheet", [(sheet(row(value(1))) + sheet(row(value(43)), "Data", attrs=' table:style-name="T"'),
                    '<style:style style:name="T" style:family="table">'
                    f'<style:table-properties table:display="{visible}"/></style:style>')
                   for visible in ("true", "false")]),
        ("formula", [(sheet(row(value(2) + formula("[.A1]" + op, 4))),) for op in ("*2", "+2")]),
        ("font", [(sheet(row(text("Test", STYLE))), font_style("table-cell", size)) for size in (8, 22)]),
    ]:
        yield pair(name + ".ods", *variants)
    for name, options in [("format", ('number:grouping="true"', 'number:grouping="false"')),
                          ("formatchange", ('number:decimal-places="0"', 'number:decimal-places="2"'))]:
        yield pair(name + ".ods", *[
            (sheet(row(value(12, STYLE))),
             cell_style("X", data="N") + number_style("N", "number",
             '<number:number number:min-integer-digits="1" ' + option +
             (' number:decimal-places="0"' if name == "format" else '') + '/>'))
            for option in options])
    rows = [row(text("Left") + EMPTY + text("After")),
            row(text("Left", ' table:number-columns-spanned="2"') + COVER + text("After"))]
    yield pair("merge.ods", *((sheet(cells),) for cells in rows))
    yield pair("tabmerge.odp", *((page(frame(sheet(cells, "Grid"))),) for cells in rows))
    yield pair("text.odp", *((page(frame(box(s))),) for s in ("Cost", "Price")))
    yield pair("order.odp", *((page(frame(box(a))) + page(frame(box(b)), "Detail"),)
                               for a, b in [("Cost", "Price"), ("Price", "Cost")]))
    yield pair("pname.odp", *((page(frame(box("Hello")), n),) for n in (" ", "  ")))
    yield pair("cue.odp", *((page(frame(box("A")) + '<presentation:notes>'
                            '<draw:frame presentation:class="notes">' + box(cue) +
                            '</draw:frame></presentation:notes>'),) for cue in ("go", "done")))
    cells = [text(v) for v in ("One", "Two", "Three", "Four")]
    yield pair("shape.odp",
               (page(frame(sheet(row("".join(cells)), "Grid", cols(4)))),),
               (page(frame(sheet(row("".join(cells[:2])) + row("".join(cells[2:])), "Grid", cols(2)))),))
    yield pair("font.odp", *((page(frame(box('<text:span text:style-name="X">Title</text:span>'))),
                              font_style("text", size)) for size in (8, 22)))

    png = png_sample()
    image = '<draw:image xlink:type="simple" xlink:href="Pictures/image.png"/>'
    yield pair("image.odp", (page(frame(image)), "", ("Pictures/image.png", png)), (page(""),))
    chart = document("content", (
        '<office:body><office:chart><chart:chart chart:class="chart:line"><chart:plot-area>'
        '<chart:series chart:values-cell-range-address="S.A1:S.A2"/></chart:plot-area>'
        + sheet(row(value(3)) + row(value(2)), columns=cols(1))
        + '</chart:chart></office:chart></office:body>'))
    obj = '<draw:object xlink:href="./Object 1" xlink:type="simple"/>'
    yield pair("chart.odp", (page(frame(obj)), "", ("Object 1/content.xml", chart)), (page(""),))


def regression_inputs(folder):
    """Generate the spreadsheet and presentation cases used for strict regression tests."""
    def ods(name, data, styles=""):
        return package(folder / (name + ".ods"), data, styles)

    def slide(name, drawing, styles=""):
        return package(folder / (name + ".odp"), page(drawing), styles)

    yield ods("bool-word", sheet(row('<table:table-cell office:value-type="boolean" '
                                     'office:boolean-value="true"/>')))
    for name, literal in [
        ("blank", "_x0020_"), ("leading", "a_x0041_"), ("lf", "_x000A_"),
        ("lower", "_x0061_"), ("mixed", "_x005F_x0041_"), ("plain", "_x0041_"),
    ]:
        yield ods("sst-" + name, sheet(row(text(literal) + formula("LEN([.A1])", len(literal)))))
        reference = sheet(row(formula(f"['{literal}'.A1]", 125))) + sheet(row(value(125)), literal)
        for collision in (False, True):
            extra = sheet(row(value(70)), "A") if collision else ""
            yield ods(f"bound-{name}-{collision}", reference + extra)
    yield ods("sheet-encoded", sheet(row(value(12)), "Control") + sheet(row(text("target")), "_x0041_"))
    yield ods("sheet-text-escapes", sheet(row(text("_x0041__x0042__x0043_"))))
    yield ods("sheet-text-hardcr", sheet(row(text("A&#13;B"))))
    grouped = (cols(1) + '<table:table-column-group table:display="false">'
               + cols(1) + '</table:table-column-group>' + cols(1))
    yield ods("cols-false-implicit", sheet(row(text("Before") + text("BUDGET") + text("After")),
                                          columns=grouped))
    hidden = row(EMPTY, hidden=True)
    ten = row(EMPTY, repeat=10, hidden=True)
    for key, rows in [
        ("blank", hidden), ("blank-after", row(value(12)) + hidden),
        ("blank-before", hidden + row(value(13))), ("ten", row(EMPTY, repeat=10) + ten),
        ("ten-padded", row(value(5)) + ten + row(value(6))),
        ("at-bound", row(EMPTY, repeat=65536) + hidden),
    ]:
        yield ods("rows-" + key, sheet(rows))

    def intersection(cells, following, protected=False, row_default="X", col_default="Y"):
        return sheet(row(cells, row_default) + row(value(following) * 3),
                     columns=cols(3, col_default),
                     attrs=' table:protected="true"' if protected else "")

    yellow = 'fo:background-color="#ffff00"'
    suppress = number_style("Hide", "number", '<number:text/>')
    percent = number_style("PC", "percentage", '<number:number number:min-integer-digits="1" '
                           'number:decimal-places="0"/><number:text>%</number:text>')
    for protected in (False, True):
        for width in (1, 2, 3):
            styles = (cell_style("X", 'fo:background-color="#6600ff"') +
                      cell_style("Y", 'fo:background-color="#009911"'))
            yield ods(f"cross-{protected}-{width}", intersection(value(11) * width, 23, protected),
                      styles)
        for axis, x, y in [("col", "Y", "X"), ("row", "X", "Y")]:
            styles = suppress + cell_style(x, data="Hide") + cell_style(y, yellow)
            yield ods(f"suppress-{axis}-{protected}", intersection(value(125) + value(99), 20, protected),
                      styles)
    for axis, a, b in [("column", "X", "Y"), ("row", "Y", "X")]:
        for key, code, fmt in [("hide", "Hide", suppress), ("pc", "PC", percent)]:
            styles = fmt + cell_style("Y", data=code) + cell_style("X", yellow)
            yield ods(f"cross-{axis}-{key}", intersection(value(10) + value(20), 6, False, a, b),
                      styles)
    for key, props, other in [("format", 'style:cell-protect="protected"', 'style:cell-protect="protected"'),
                              ("yellow", yellow, 'fo:background-color="#ff0000"')]:
        styles = number_style("N", "number", "<number:text/>") + cell_style("X", props, "N")
        yield ods("cross-num-" + key, intersection(value(12) + value(24), 77),
                  styles + cell_style("Y", other))

    date_row = row('<table:table-cell office:value-type="date" '
                   'office:date-value="2025-05-01T11:00:00"/>' + value(9))
    time_row = row('<table:table-cell office:value-type="time" office:time-value="PT12H20M"/>' + value(19))
    financial = row(value(3) + value(-4))
    recalc = row(value(5) + value(-10)) + row(
        '<table:table-cell office:value-type="time" office:time-value="PT12H"/>')
    data = sheet(row(value(125)) + row(value(17)), "Data")
    for key, expression, cache in [
        ('expr-bool', '1=1', 1),
        ('expr-date-if', 'IF(1;[.A1];0)', 1),
        ('expr-date-max', 'MAX([.A1];1)', 1),
        ('expr-date-plus', '[.A1]+1', 1),
        ('expr-date-ref', '[.A1]', 1),
        ('expr-date-sum', 'SUM([.A1])', 1),
        ('expr-if-true', 'IF(1;TRUE();0)', 1),
        ('expr-implicit-percent', '25%', 1),
        ('expr-indirect-ref', 'INDIRECT("S.A1")', 1),
        ('expr-isblank', 'ISBLANK([.A5])', 1),
        ('expr-istext', 'ISTEXT([.A1])', 1),
        ('expr-not', 'NOT(0)', 1),
        ('expr-time-ref', '[.A2]', 1),
        ('expr-true', 'TRUE()', 1),
        ('func-fv', 'FV(0.1;2;3)', 1),
        ('func-irr', 'IRR([.A1:.B1])', 1),
        ('func-npv', 'NPV(0.1;[.A1:.B1])', 1),
        ('func-pmt', 'PMT(0.05;12;1000)', 1),
        ('func-pv', 'PV(0.1;12;10)', 1),
        ('func-rate', 'RATE(12;-100;1000)', 1),
        ('recalc-boolean', '1=1', 1),
        ('recalc-currency', 'PMT(0.05;12;1000)', -112.825410020815),
        ('recalc-dot-quoted', 'INDIRECT("\'Data\'.A1")', 125),
        ('recalc-dot', 'INDIRECT("Data.A1")', 125),
        ('recalc-exclam', 'INDIRECT("Data!A1")', 125),
        ('recalc-fix', 'INDIRECT("$Data.$A$1")', 125),
        ('recalc-indirectname', 'INDIRECT("Data.A1";1)', 125),
        ('recalc-indirectrange', 'SUM(INDIRECT("Data.A1:Data.A2"))', 142),
        ('recalc-irr', 'IRR([.A1:.B1])', 1),
        ('recalc-localdot', 'INDIRECT(".A1")', 5),
        ('recalc-offset-date', '[.A2]', 0.5),
        ('recalc-percent', '25%', 0.25),
        ('recalc-same', 'INDIRECT("S.A1")', 5),
        ('recalc-sheet', 'INDIRECT("Data")', 125),
    ]:
        first = (recalc if key.startswith("recalc-") else
                 financial if key.startswith("func-") else date_row + time_row)
        yield ods(key, sheet(first + row(formula(expression, cache)))
                  + (data if key.startswith("recalc-") else ""))

    number = '<number:number number:decimal-places="2"/>'
    symbol = '<number:currency-symbol/>'
    pct = number + '<number:text>%</number:text>'
    for key, family, tokens in [
        ("format-bool", "boolean", "<number:boolean/>"),
        ("format-currency", "currency", symbol + '<number:number number:min-integer-digits="1" '
         'number:decimal-places="2"/>'),
        ("format-exp", "number", '<number:scientific-number number:min-integer-digits="1" '
         'number:decimal-places="2" number:min-exponent-digits="2"/>'),
        ("format-zero", "text", "<number:text/>"),
        ("minimum-float", "number", number), ("minimum-tiny", "percentage", pct),
        ("num-bool", "boolean", "<number:boolean/>"), ("num-cents", "currency", number + symbol),
        ("num-currency-default", "currency", symbol + number), ("num-empty", "text", "<number:text/>"),
        ("num-exponent", "number", '<number:scientific-number number:decimal-places="2" '
         'number:min-exponent-digits="3"/>'), ("num-pct", "percentage", pct),
    ]:
        if key.startswith("format-"):
            name, numbers = "Show", ("ABC", 125, 0)
        elif key.startswith("minimum-"):
            name, numbers = "Measure", (0, 0.1, 45)
        else:
            name, numbers = "N", (12, -3, "ABC") if key == "num-empty" else (12, 12345, 0)
        styles = number_style(name, family, tokens) + cell_style("X", data=name)
        values = "".join(text(x, STYLE) if isinstance(x, str) else value(x, STYLE) for x in numbers)
        yield ods(key, sheet(row(values)), styles)

    for key, separator in [("tab", "\t"), ("break", "\n"), ("spaces", "    ")]:
        run = f'<text:span text:style-name="T">Amount{separator}Due</text:span>'
        yield slide("literal-" + key, frame(box(run), 16), font_style("text", 18, "T"))
    for key, content in [
        ("before", "<text:s/>  A"), ("hardcr", "A&#13;B"), ("lf", "A\nB"), ("multi", "A    B"),
        ("multispan", "A <text:span> B</text:span> C"), ("onlyspaces", "  "),
        ("tab", "A\tB"), ("trim", "  Loss  "),
    ]:
        yield slide("slide-text-" + key, frame(box(content)))
    span = ' table:number-columns-spanned="2" table:number-rows-spanned="2"'
    rows = row(text("Merged", span) + COVER + text("C1")) + row(COVER * 2 + text("C2"))
    yield slide("multimerge-plain", frame(sheet(rows, "", "<table:table-column/>" * 3), 18, 8))
    yield slide("table-unnamed-both", frame(sheet(rows, ""), 15, 6))
