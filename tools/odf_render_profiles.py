"""Context pairs for populated Calc sheets and positioned Impress objects."""

if __package__:
    from . import odf_render_samples as odf
else:
    import odf_render_samples as odf


def bill(folder, name, *, font="Liberation Sans", alignment="start", weight="normal",
         emphasis="normal", size=10, color="#003366", width="3cm", height=18, margin="2cm",
         vertical="top", paper="letter", formula="[.A2]+[.B2]", hidden=False,
         extra="", second=False, title="Sales", amount="32", date="2025-08-15"):
    """A printed worksheet with a merged heading, two operands and an ISO date."""
    w, h = ("8.5in", "11in") if paper == "letter" else ("21cm", "29.7cm")
    master = ('<office:automatic-styles><style:page-layout style:name="Paper">'
              f'<style:page-layout-properties fo:page-width="{w}" fo:page-height="{h}" '
              f'fo:margin="{margin}"/></style:page-layout></office:automatic-styles>'
              '<office:master-styles><style:master-page style:name="M" '
              'style:page-layout-name="Paper"/></office:master-styles>')
    styles = (odf.number_style("Decimal", "number",
                               '<number:number number:decimal-places="2" number:min-integer-digits="1"/>')
              + odf.number_style("Day", "date", '<number:year number:style="long"/>'
                                 '<number:text>-</number:text><number:month number:style="long"/>'
                                 '<number:text>-</number:text><number:day number:style="long"/>')
              + '<style:style style:name="Page" style:family="table" style:master-page-name="M"/>'
              '<style:style style:name="Col" style:family="table-column">'
              f'<style:table-column-properties style:column-width="{width}"/></style:style>'
              '<style:style style:name="Row" style:family="table-row">'
              f'<style:table-row-properties style:row-height="{height}pt"/></style:style>')
    for key, token in (("X", ""), ("Money", "Decimal"), ("Date", "Day")):
        ref = f' style:data-style-name="{token}"' if token else ""
        styles += (f'<style:style style:name="{key}" style:family="table-cell"{ref}>'
                   f'<style:table-cell-properties style:vertical-align="{vertical}"/>'
                   f'<style:paragraph-properties fo:text-align="{alignment}"/>'
                   f'<style:text-properties fo:font-family="{font}" fo:font-size="{size}pt" '
                   f'fo:font-weight="{weight}" fo:font-style="{emphasis}" fo:color="{color}"/>'
                   '</style:style>')
    cols = '<table:table-column table:style-name="Col" table:number-columns-repeated="4"/>'
    row = '<table:table-row table:style-name="Row">'
    cells = (row + odf.text(title, odf.STYLE + ' table:number-columns-spanned="2"') + odf.COVER
             + '</table:table-row>' + row + odf.value(amount, odf.STYLE)
             + odf.value(8, ' table:style-name="Money"')
             + odf.formula(formula, int(amount) + 8).replace('<table:table-cell ',
                 '<table:table-cell table:style-name="Money" ')
             + f'<table:table-cell table:style-name="Date" office:value-type="date" '
             f'office:date-value="{date}"/></table:table-row>')
    if hidden:
        cols += '<table:table-column table:style-name="Col" table:visibility="collapse"/>'
        cells += ('<table:table-row table:style-name="Row" table:visibility="collapse">'
                  + odf.text("Draft", odf.STYLE) + '</table:table-row>')
    body = "".join(odf.sheet(cells, key, cols, ' table:style-name="Page"' + extra)
                   for key in (("April", "May") if second else ("April",)))
    return odf.package(folder / (name + ".ods"), body, styles, master=master)


def accepted(folder):
    for name, options in [
        ("account", {}),
        ("totals", dict(font="Arial", size=12, height=24, alignment="end",
                        weight="bold", emphasis="italic", width="3.5cm")),
        ("bands", dict(alignment="center", hidden=True, second=True, width="4cm")),
        ("fixed", dict(alignment="center", paper="a4", size=11, color="#990044")),
    ]:
        targets = ("xlsx",) if "paper" in options else ("xlsx", "xlsb")
        yield bill(folder, name, **options), targets
    yield bill(folder, "legacy", margin="1.5cm"), ("xls", "xlsx", "xlsb")
    yield bill(folder, "regional", margin="1.5cm", hidden=True, second=True, width="3.5cm"), ("xls", "xlsx", "xlsb")

    yield deck(folder, "graphic", visible_text=False), ("pptx",)
    yield deck(folder, "image", visible_text=False, picture=True), ("pptx",)


def refused(folder):
    yield deck(folder, "speaker", visible_text=False, notes=note_frame()), ("pptx",)
    for name, options in [
        ("notes", dict(notes=note_frame())),
        ("title", dict(outline=False, shape=None)),
        ("wide", dict(title="Annual Budget", page_size=("28cm", "15.75cm"), end=True)),
        ("classic", dict(title="Annual Budget", page_size=("28cm", "21cm"))),
        ("letter-slide", dict(title="Annual Budget", page_size=("25.4cm", "19.05cm"))),
        ("large-wide", dict(title="Annual Budget", page_size=("33.867cm", "19.05cm"))),
        ("paragraph", dict(points=12, shape=None)),
        ("rect", dict(points=14, end=True)),
        ("photo", dict(picture=True, points=10, background="#fff5ee")),
    ]:
        yield deck(folder, name, **options), ("pptx",)


    yield bill(folder, "large-font", margin="1.5cm", size=16, height=20, weight="bold",
               font="Arial", title="Value", amount="0", second=True), ("xls",)
    yield bill(folder, "tight-row", margin="1.5cm", size=14, height=16, weight="bold",
               title="Start Range", amount="1"), ("xls",)
    yield bill(folder, "biff-margin"), ("xls",)
    yield bill(folder, "binary-a4", paper="a4"), ("xlsb",)
    yield deck(folder, "shifted-note", notes=note_frame("1cm")), ("pptx",)
    yield deck(folder, "bulleted", bullet=True), ("pptx",)
    yield deck(folder, "simple-table", table=True), ("pptx",)
    yield deck(folder, "portrait", page_size=("19cm", "25cm")), ("pptx",)
    yield deck(folder, "leading", line="100%"), ("pptx",)
    yield deck(folder, "missing-paint", fill=None), ("pptx",)
    yield deck(folder, "ellipse", shape="ellipse"), ("pptx",)
    yield deck(folder, "off-grid", position="5cm"), ("pptx",)
    yield bill(folder, "computed", formula='INDIRECT("A2")+8'), ("xlsx",)
    yield bill(folder, "inherited", formula="[.D1]+[.B2]"), ("xlsx",)
    yield bill(folder, "oversize", width="8cm"), ("xlsx",)
    yield bill(folder, "over-page", width="4.5cm", hidden=True), ("xlsx", "xlsb")


def deck(folder, name, *, title="Budget", text="Sales outlook", points=18, foreground="#213769",
         background="#ffffff", position="2.54cm", line=None, picture=False, shape="rectangle",
         outline=True, end=False, notes="", fill="solid", bullet=False, table=False,
         page_size=("25cm", "18cm"), visible_text=True):
    """A title and body with separate paragraph, character and graphic styles."""
    styles = ('<style:style style:name="Page" style:family="drawing-page">'
              f'<style:drawing-page-properties draw:fill="solid" draw:fill-color="{background}"/>'
              '</style:style>'
              '<style:style style:name="Box" style:family="presentation">'
              '<style:graphic-properties draw:stroke="none" draw:fill="none" '
              'draw:textarea-vertical-align="top" fo:padding="0cm"/></style:style>'
              '<style:style style:name="P" style:family="paragraph">'
              f'<style:paragraph-properties fo:text-align="start" fo:line-height="{line or str(points + 4) + "pt"}"/>'
              '</style:style><style:style style:name="F" style:family="text">'
              '<style:text-properties fo:font-family="Liberation Sans" '
              f'fo:font-size="{points}pt" fo:color="{foreground}"/></style:style>')

    def block(role, content, y):
        return (f'<draw:frame presentation:class="{role}" presentation:style-name="Box" '
                f'svg:x="2cm" svg:y="{y}" svg:width="18cm" svg:height="3cm">'
                '<draw:text-box><text:p text:style-name="P">'
                f'<text:span text:style-name="F">{content}</text:span></text:p>'
                '</draw:text-box></draw:frame>')

    items = block("title", title, position) if visible_text else ""
    if visible_text and outline:
        body = block("outline", text, "7.62cm")
        if bullet:
            styles += ('<text:list-style style:name="B"><text:list-level-style-bullet '
                       'text:level="1" text:bullet-char="•"/></text:list-style>')
            body = body.replace("<text:p ", '<text:list text:style-name="B"><text:list-item><text:p ')
            body = body.replace("</text:p>", "</text:p></text:list-item></text:list>")
        items += body
    if table:
        items += ('<draw:frame svg:x="11cm" svg:y="11cm" svg:width="6cm" svg:height="2cm">'
                  '<table:table table:name="Grid"><table:table-column/><table:table-row>'
                  '<table:table-cell><text:p>Item</text:p></table:table-cell>'
                  '</table:table-row></table:table></draw:frame>')
    if shape:
        paint = f'draw:fill="{fill}" draw:fill-color="#4488aa"' if fill else ""
        styles += ('<style:style style:name="Ink" style:family="graphic">'
                   f'<style:graphic-properties {paint} draw:stroke="solid" '
                   'svg:stroke-color="#225566" svg:stroke-width="0.03cm"/></style:style>')
        items += ('<draw:custom-shape draw:style-name="Ink" svg:x="2cm" svg:y="11cm" '
                  'svg:width="6cm" svg:height="3cm">'
                  f'<draw:enhanced-geometry draw:type="{shape}"/></draw:custom-shape>')
    media = None
    if picture:
        media = ("Pictures/image.png", odf.png_sample())
        items += ('<draw:frame svg:x="12cm" svg:y="11cm" svg:width="4cm" svg:height="3cm">'
                  '<draw:image xlink:type="simple" xlink:href="Pictures/image.png"/></draw:frame>')
    attrs = ' draw:style-name="Page"'
    pages = odf.page(items + notes, title, attrs)
    if end:
        pages += odf.page(block("title", "Summary", position), "Summary", attrs)
    master = odf.MASTER.replace("25cm", page_size[0]).replace("18cm", page_size[1])
    return odf.package(folder / (name + ".odp"), pages, styles, media, master=master)

def note_frame(x="1.905cm"):
    return ('<presentation:notes><draw:frame presentation:class="notes" '
            f'presentation:style-name="Box" svg:x="{x}" svg:y="12.065cm" '
            'svg:width="15.239cm" svg:height="11.429cm"><draw:text-box>'
            '<text:p text:style-name="P"><text:span text:style-name="F">Details</text:span>'
            '</text:p></draw:text-box></draw:frame></presentation:notes>')
