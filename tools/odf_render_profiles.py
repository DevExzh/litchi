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
        ("bands", dict(alignment="center", hidden=True, second=True)),
        ("fixed", dict(alignment="center", paper="a4", size=11, color="#990044")),
    ]:
        targets = ("xlsx",) if "paper" in options else ("xlsx", "xlsb")
        yield bill(folder, name, **options), targets
    yield bill(folder, "legacy", margin="1.5cm"), ("xls",)
    yield bill(folder, "regional", margin="1.5cm", hidden=True, second=True), ("xls",)


def refused(folder):
    yield bill(folder, "computed", formula='INDIRECT("A2")+8'), ("xlsx",)
    yield bill(folder, "inherited", formula="[.D1]+[.B2]"), ("xlsx",)
    yield bill(folder, "oversize", width="8cm"), ("xlsx",)
