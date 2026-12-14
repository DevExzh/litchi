"""Paired positive and negative rendering cases for Word import."""
from base64 import b64encode
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from PIL import Image


def paragraph(text):
    return f"<text:p>{text}</text:p>"


MIME = "application/vnd.oasis.opendocument.text"


def odf_part(root, contents):
    mime = f'office:mimetype="{MIME}" ' if root == "document" else ""
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<office:{root} xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
        'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
        'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
        'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
        'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
        'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
        f'{mime}office:version="1.3">{contents}</office:{root}>'
    )


def flat(body, styles=""):
    return odf_part("document", f"{styles}<office:body><office:text>{body}</office:text></office:body>")


def direct(family, properties, body):
    styles = (
        f'<office:automatic-styles><style:style style:name="Direct" style:family="{family}">'
        f'<style:{family}-properties {properties}/></style:style></office:automatic-styles>'
    )
    return flat(body, styles)


def pairs():
    """Each accepted context is paired with a combination outside the contract."""
    text = [f"Paragraph {i}. A short letter, sent by post." for i in range(1, 63)]
    yield "paragraphs", r"\par ".join(text), r"First\par\fs44\par Last"
    yield "format", r"{\b1 Bold} and {\i1 italic}.", r"Alpha{\b Beta\par Gamma}Delta"
    yield "size", r"\fs28 Title\fs20  small\par\fs24 Normal", r"\fs200 Title"
    yield "underline", r"Here \ul1 underlined\ul0  text.", r"\ul1\ulc1 Underlined"
    colors = r"{\colortbl;\red200\green0\blue0;}"
    yield "color", colors + r"\cf1 Red\cf0  default", colors + r"\cf1\v Hidden"
    yield "alignment", r"\qc Center\par\qr Right", r"Alpha{\qr Beta}Delta\par End"
    yield "indent", r"\li720\ri360\fi-180 First\par Next", r"\li18000 Far"
    yield "spacing", r"\sa120 First\par Next", r"\saauto1 First\par Next"
    yield "leading", r"\sl300\slmult1 First\par Next", r"\sl30\slmult0 First\par Next"
    yield "tabs", r"\tx1440 Name\tab Quantity", r"\tqdec\tx1440 Name\tab 15.5"
    yield "unicode", r"\uc1 Caf\u233? \u937? \u1046?", r"{\uc1 A\u233\v HiddenText}Visible"
    yield "reset", r"\pard\plain Regular\par Second", r"\plain\v Hidden\par Second"
    yield "margin", (r"\paperw12240\paperh15840\margl1440\margr1440\margt1440"
                     r"\margb1440\gutter720 Letter"), r"\paperw1200\paperh1800 Narrow"
    yield "page-docx", r"First\page Next", r"First\page\page Next"
    yield "line", r"First\line Next", r"\qj First\line Next"
    yield "link-docx", (r'Hello {\field{\*\fldinst HYPERLINK "https://example.org/" }'
                        r'{\fldrslt world}}!'), r'{\field{\*\fldinst TITLE "Spring"}{\fldrslt Pear}}'
    yield "link-empty", (r'{\field{\*\fldinst HYPERLINK "https://example.org"}'
                         r'{\fldrslt }}End'), (r'{\field{\*\fldinst HYPERLINK "https://example.org"'
                                               r' \\o "Hint"}{\fldrslt }}End')
    yield "anchor-docx", (r'{\field{\*\fldinst HYPERLINK \\l "Here"}{\fldrslt First}}\par '
                     r'{\*\bkmkstart Here}Next{\*\bkmkend Here}'), (
                         r'{\field{\*\fldinst HYPERLINK \\l "Missing"}{\fldrslt First}}')
    yield "before", r"\sb120 First\par Next", r"\sb120\sa240 First\par Next"
    yield "columns-docx", r"\cols2\column First\par", r"\cols3\column First"
    yield "automatic-color", r"\cbpat0\cf0 Text", r"\cbpat1\cf0 Text"
    yield "punctuation", (r"One\emdash Two\endash Three\par Item\bullet "
                          r"Name\line Next"), r"\uc1 A\u233\~Text"
    yield "terminal-space", r"Name\emspace\par Title", r"Name\emspace Here"
    yield "explicit-japanese-docx", (
        r"\ansicpg1252\deff0\nouicompat\deflang1033"
        r"{\fonttbl{\f0\fnil\fcharset128 Arial Unicode MS;}}\f0\fs24\'92\'86\'9a\'a0"
    ), r"\uc1 \u20013?\u22283?"
    fonts = (r"\ansicpg1252\deff0\deflang2057{\fonttbl{\f0\fnil\fcharset0 Calibri;}}"
             r"{\*\generator Writer;}" "\r\n" r"\viewkind4\uc1\pard\sa200\sl276\slmult1"
             r"\lang9\f0\fs22 Test\par")
    yield "language", fonts, fonts.replace(r"\viewkind4", r"\viewkind5")
    revision = r"{\*\revtbl {Unknown;}{Lee;}}Before{\revised\revauth1 New}After"
    yield "revision-docx", revision, revision.replace("New", r"New\revised0 keep")
    for name, code, label in [
        ("decimal", "0", r"{\leveltext\'02\'00.;}{\levelnumbers\'01;}"),
        ("bullet-docx", "23", r"{\leveltext\'01\'95;}{\levelnumbers;}"),
    ]:
        definition = (r"{\*\listtable{\list\listtemplateid1\listsimple{\listlevel\levelnfc"
                      + code + r"\leveljc0\levelfollow0\levelstartat1" + label
                      + r"\li720\fi-720}\listid1}}{\*\listoverridetable"
                      r"{\listoverride\listid1\listoverridecount0\ls1}}")
        items = r"\par ".join(r"\pard\li720\fi-720\ls1\ilvl0 " + t for t in ["First", "Next"])
        yield name, definition + items, definition + items.replace(r"\ilvl0", r"\ilvl1")
    for font in ("Arial", "Calibri", "Times New Roman", "Courier New", "Liberation Mono"):
        header = r"\deff0{\fonttbl{\f0\fnil\fcharset0 " + font + ";}}"
        yield ("font-" + font.replace(" ", "-"),
               header + r"\pard\f0\fs22 Word document.\par Second row.",
               header + r"\f0 First\plain Reset")
    row = r"\trowd\cellx2400\cellx4800\pard\intbl One\cell Two\cell\row "
    yield "table", row * 2, row.replace(r"\cellx2400", r"\cellx50")
    yield "plain.fodt", flat("".join(map(paragraph, text))), flat(paragraph("كتابة"))
    yield "unicode.fodt", flat(paragraph("Café Ωμέγα Привет")), flat(paragraph("東京"))
    yield "tabs.fodt", flat(paragraph("A<text:tab/>B")), flat(paragraph("A<text:s/>B"))
    yield "line.fodt", flat(paragraph("A<text:line-break/>B")), flat(paragraph("A<text:s/>"))
    body = paragraph("First") + '<text:p text:style-name="Direct">Next</text:p>'
    for name, prop in [
        ("alignment", 'fo:text-align="right"'),
        ("break", 'fo:break-before="page"'),
        ("indent", 'fo:margin-left="0.5in" fo:text-indent="0.25in"'),
        ("spacing", 'fo:margin-top="6pt" fo:margin-bottom="12pt"'),
    ]:
        yield name + ".fodt", direct("paragraph", prop, body), direct(
            "paragraph", prop, body.replace("Next", "Next<text:s/>"))
    span = '<text:span text:style-name="Direct">Middle</text:span>'
    for name, prop in [
        ("font", 'fo:font-family="Arial"'), ("size", 'fo:font-size="16pt"'),
        ("bold", 'fo:font-weight="bold"'), ("italic", 'fo:font-style="italic"'),
        ("color", 'fo:color="#c00000"'), ("underline", 'style:text-underline-style="solid"'),
    ]:
        yield name + ".fodt", direct("text", prop, paragraph("Start " + span + " End")), direct(
            "text", prop, paragraph(span.replace("Middle", span)))
    labels = (
        '<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
        '<style:list-level-label-alignment text:label-followed-by="listtab" '
        'text:list-tab-stop-position="0.5in" fo:margin-left="0.5in" fo:text-indent="-0.5in"/>'
        '</style:list-level-properties>'
    )
    for kind, attrs, name in [
        ("number", 'style:num-format="1" style:num-suffix="."', "numbers.fodt"),
        ("bullet", 'text:bullet-char="•"', "bullets-docx.fodt"),
    ]:
        style = (
            '<office:automatic-styles><text:list-style style:name="Steps">'
            f'<text:list-level-style-{kind} text:level="1" {attrs}>{labels}'
            f'</text:list-level-style-{kind}></text:list-style></office:automatic-styles>'
        )
        items = "".join("<text:list-item>" + paragraph(t) + "</text:list-item>"
                        for t in ["First", "Next"])
        body = '<text:list text:style-name="Steps">' + items + '</text:list>'
        yield name, flat(body, style), flat(body, style.replace(labels, ""))
    row = ("<table:table-row>" + "".join("<table:table-cell>" + paragraph(t)
           + "</table:table-cell>" for t in ["One", "Next"]) + "</table:table-row>")
    table = "<table:table><table:table-column/><table:table-column/>" + row + "</table:table>"
    yield "grid-docx.fodt", flat(table), flat(table.replace("Next", "x" * 120))
    stream = BytesIO()
    Image.new("RGB", (48, 48), "red").save(stream, "PNG", dpi=(96, 96))
    png = stream.getvalue()
    pic = r"{\pict\pngblip\picw48\pich48\picwgoal720\pichgoal720 " + png.hex() + "}"
    yield "picture", pic, pic.replace(r"\picwgoal720", r"\picwgoal0")
    frame = ('<draw:frame text:anchor-type="as-char" svg:width="0.5in" svg:height="0.5in">'
             '<draw:image><office:binary-data>' + b64encode(png).decode()
             + '</office:binary-data></draw:image></draw:frame>')
    yield "picture.fodt", flat(paragraph(frame)), flat(paragraph(
        frame.replace('text:anchor-type="as-char"', "")))


def contexts(directory: Path):
    for name, positive, negative in pairs():
        for expected, data in (("required", positive), ("refuse", negative)):
            path = directory / f"{expected}-{name}"
            if not name.endswith(".fodt"):
                path = path.with_suffix(".rtf")
                data = r"{\rtf1\ansi " + data + "}"
            path.write_text(data, encoding="utf-8")
            for target in ("docx", "doc"):
                if path.stem.endswith("-docx") and target == "doc":
                    yield path, target, "refuse"
                elif expected == "required" and name in {"picture", "explicit-japanese-docx"}:
                    yield path, target, "ImplicitLanguage"
                elif expected == "required" and name.endswith(".fodt"):
                    yield path, target, "ImplicitPageSize"
                elif expected == "required" and (
                    # Missing font resources or mark formatting.
                    name.startswith("font-") or name == "language"
                    or (target == "docx" and name == "size")
                    # Binary tab intervals, hanging geometry and section width.
                    or (target == "doc" and name in {"tabs", "decimal", "table"})
                ):
                    yield path, target, "readback"
                else:
                    yield path, target, expected

    # These declarations remove the locale and import-profile defaults.
    paragraph_style = (
        '<style:style style:name="Direct" style:family="paragraph">'
        '<style:paragraph-properties fo:widows="2" fo:orphans="2" fo:text-align="left" style:writing-mode="lr-tb"/>'
        '<style:text-properties style:letter-kerning="true" fo:font-family="Times New Roman" '
        'fo:font-size="12pt" fo:language="en" fo:country="US"/></style:style>'
    )
    page = (
        '<style:page-layout style:name="Page"><style:page-layout-properties '
        'fo:page-width="8.5in" fo:page-height="11in" fo:margin="56.7pt" style:writing-mode="lr-tb"/>'
        '</style:page-layout>'
    )
    master = (
        '<office:master-styles><style:master-page style:name="Standard" '
        'style:page-layout-name="Page"/></office:master-styles>'
    )
    style = f"<office:automatic-styles>{paragraph_style}{page}</office:automatic-styles>{master}"
    text = '<text:p text:style-name="Direct">AVAV To Wo 11</text:p>'
    for name, layout, expected in [
        ("explicit-widows", style, "required"),
        ("explicit-a4", style.replace("8.5in", "595.3pt").replace("11in", "841.9pt"), "required"),
        ("no-direction", style.replace('style:writing-mode="lr-tb"', ''), "ImplicitWritingDirection"),
        ("no-kerning", style.replace('style:letter-kerning="true"', ''), "ImplicitKerning"),
        ("no-paragraph-direction", style.replace('style:writing-mode="lr-tb"', '', 1),
         "ImplicitWritingDirection"),
        ("no-alignment", style.replace('fo:text-align="left"', ''), "ImplicitParagraphAlignment"),
        ("no-margins", style.replace('fo:margin="56.7pt"', ''), "ImplicitPageMargins"),
        ("side-margins", style.replace('fo:margin="56.7pt"', (
            'fo:margin-top="1in" fo:margin-bottom="1in" fo:margin-left="2in" fo:margin-right="1in"'
        )), "required"),
        ("signed-horizontal-margin", style.replace('fo:margin="56.7pt"', (
            'fo:margin-top="1in" fo:margin-bottom="1in" fo:margin-left="-0in" fo:margin-right="1in"'
        )), "required"),
        ("mixed-margins", style.replace('fo:margin="56.7pt"', (
            'fo:margin-left="2in" fo:margin="1in"'
        )), "ImplicitPageMargins"),
        ("no-font", style.replace('fo:font-family="Times New Roman"', ''), "ImplicitFontFamily"),
        ("no-size", style.replace('fo:font-size="12pt"', ''), "ImplicitFontSize"),
        ("no-language", style.replace('fo:language="en" fo:country="US"', ''), "ImplicitLanguage"),
        ("named-body", style.replace('style:name="Standard"', 'style:name="Custom"')
         .replace('style:family="paragraph"', 'style:family="paragraph" style:master-page-name="Custom"'),
         "required"),
        ("unused-master", style.replace('style:name="Standard"', 'style:name="Custom"'),
         "ImplicitPageSize"),
    ]:
        path = directory / f"{name}.fodt"
        path.write_text(flat(text, layout), encoding="utf-8")
        for target in ("docx", "doc"):
            yield path, target, expected

    for side in ("right", "center"):
        aligned = style.replace('fo:text-align="left"', f'fo:text-align="{side}"')
        for tail in ("", " "):
            path = directory / f"aligned-{side}-{len(tail)}.fodt"
            body = text.replace("</text:p>", tail + "</text:p>")
            path.write_text(flat(body, aligned), encoding="utf-8")
            for target in ("docx", "doc"):
                yield path, target, "readback" if tail else "required"

    # Each paragraph must establish its own script. A letter in a
    # different run of the same paragraph still supplies context.
    for family in ("rtf", "fodt"):
        for letter in ("", "A"):
            path = directory / f"script-{len(letter)}.{family}"
            if family == "rtf":
                body = r"{\rtf1\ansi Heading\par \u8364?" + letter + r"\par End}"
            else:
                body = flat(text.replace("AVAV To Wo 11", "€" + letter), style)
            path.write_text(body, encoding="utf-8")
            for target in ("docx", "doc"):
                yield path, target, "required" if letter else "ImplicitLanguage"

    # Style names are unique within a family. A colour table entry
    # requires its own semicolon, even at the end of a group.
    for case, first, expected in [
        ("same-family", paragraph_style.replace("12pt", "20pt"), "DuplicateStyleName"),
        ("different-family", '<style:style style:name="Direct" style:family="text">'
         '<style:text-properties fo:font-size="20pt"/></style:style>', "required"),
    ]:
        path = directory / f"style-name-{case}.fodt"
        path.write_text(flat(text, style.replace(paragraph_style, first + paragraph_style)),
                        encoding="utf-8")
        for target in ("docx", "doc"):
            yield path, target, expected

    for end, name in [(";", "terminated"), ("", "unterminated"), (" ", "space")]:
        path = directory / f"color-{name}.rtf"
        path.write_text(r"{\rtf1\ansi {\colortbl;\red255\green0\blue0" + end
                        + r"}Alpha {\cf1 beta} gamma}", encoding="ascii")
        for target in ("docx", "doc"):
            yield path, target, "required" if end == ";" else "UnterminatedColorEntry"

    # Two half-inch margins leave either exactly one inch or one twip less.
    for axis, size in [("width", "8.5in"), ("height", "11in")]:
        for extent, expected in [("144pt", "required"), ("143.95pt", "InsufficientTextArea")]:
            path = directory / f"text-area-{axis}-{extent}.fodt"
            layout = style.replace(f'fo:page-{axis}="{size}"', f'fo:page-{axis}="{extent}"')
            layout = layout.replace('fo:margin="56.7pt"', 'fo:margin="36pt"')
            path.write_text(flat(text, layout), encoding="utf-8")
            for target in ("docx", "doc"):
                yield path, target, expected

    yield from value_cases(directory, text, style)

    # A package must select the page from styles.xml. Its body can
    # declare the paragraph style in the content part.
    content = odf_part("document-content", (
        f"<office:automatic-styles>{paragraph_style}</office:automatic-styles>"
        f"<office:body><office:text>{text}</office:text></office:body>"))
    styles = odf_part("document-styles", (
        f"<office:automatic-styles>{page}</office:automatic-styles>{master}"))
    path = directory / "explicit-layout.odt"
    with ZipFile(path, "w") as package:
        package.writestr("mimetype", MIME)
        package.writestr("content.xml", content)
        package.writestr("styles.xml", styles)
        package.writestr("META-INF/manifest.xml", (
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" '
            'manifest:version="1.3">'
            f'<manifest:file-entry manifest:full-path="/" manifest:media-type="{MIME}"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
            '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'
            '</manifest:manifest>'
        ))
    for target in ("docx", "doc"):
        yield path, target, "required"


def value_cases(directory, text, style):
    """Exercise spelling changes without altering unrelated style properties."""
    long = "0" * 128
    for name, value, expected in [
        ("decimal", "1.5in", "required"), ("leading-dot", ".5in", "required"),
        ("trailing-dot", "1.in", "required"), ("zeros", "01.0000in", "required"),
        ("negative-zero", "-0in", "refuse"), ("plus", "+1in", "refuse"),
        ("leading-space", " 1in", "refuse"), ("trailing-space", "1in ", "refuse"),
        ("internal-space", "1 in", "refuse"), ("exponent", "1e0in", "refuse"),
        ("upper", "1IN", "refuse"), ("missing-unit", "1", "refuse"),
        ("infinite", "infin", "refuse"), ("nan", "NaNin", "refuse"),
        ("long-integer", long + "1in", "refuse"),
        ("long-fraction", "1." + long + "in", "refuse"),
        ("percent", "100%", "refuse"),
    ]:
        path = directory / f"value-margin-{name}.fodt"
        data = flat(text, style.replace('fo:margin="56.7pt"', f'fo:margin="{value}"'))
        path.write_text(data, encoding="utf-8")
        for target in ("docx", "doc"):
            yield path, target, expected

    for name, attribute, variants in [
        ("size", "fo:font-size", ["+12pt", " 12pt", "12pt ", "1.2e1pt", ".5pt", "12.pt",
                                 "12PT", "12", "infpt", "NaNpt", long + "12pt"]),
        ("relative", "fo:font-size", ["100%", "+100%", "1e2%", "100.%", " 100%", long + "100%"]),
        ("language", "fo:language", ["en ", " en", "EN", "en-US", "en_US", "+en"]),
        ("country", "fo:country", ["us", "US ", " US", "USA", "00"]),
        ("widows", "fo:widows", ["+2", "2.", "2e0", "2 ", long + "2"]),
    ]:
        for index, value in enumerate(variants):
            begin, rest = style.split(f'{attribute}="', 1)
            edited = begin + f'{attribute}="{value}"' + rest.split('"', 1)[1]
            path = directory / f"value-{name}-{index}.fodt"
            path.write_text(flat(text, edited), encoding="utf-8")
            for target in ("docx", "doc"):
                yield path, target, "refuse"

    for index, value in enumerate(["#+00000", "#AA+0FF", "#00GG00", "#abc", "abcdef",
                                   "#000000 ", " #000000", "#" + long]):
        edited = style.replace("<style:text-properties ", f'<style:text-properties fo:color="{value}" ')
        path = directory / f"value-color-{index}.fodt"
        path.write_text(flat(text, edited), encoding="utf-8")
        for target in ("docx", "doc"):
            yield path, target, "refuse"

    # RTF arguments stop at the first non-digit. A suffix is text, not
    # part of a fractional or exponential control parameter.
    for name, control, expected in [
        ("plus", r"\fs+24", "refuse"), ("leading-space", r"\fs 24", "refuse"),
        ("delimited", r"\fs24", "required"), ("leading-dot", r"\fs.5", "refuse"),
        ("trailing-dot", r"\fs24.", "required"), ("unit", r"\fs24pt", "required"),
        ("exponent", r"\fs24e0", "required"), ("percent", r"\fs24%", "required"),
        ("nan", r"\fsNaN", "refuse"), ("infinite", r"\fsinf", "refuse"),
        ("long-size", r"\fs" + long + "24", "refuse"),
        ("long-margin", r"\margl" + long + "1440", "refuse"),
        ("long-unicode", r"\u" + long + "233?", "refuse"),
        ("long-language", r"\deflang" + long + "1033", "refuse"),
        ("unknown-language", r"\deflang32767", "refuse"),
        ("plus-language", r"\lang+1033", "refuse"),
        ("oversized-color", r"{\colortbl;\red256\green0\blue0;}\cf1 Red\cf0", "refuse"),
        ("long-color", r"{\colortbl;\red" + long + r"255\green0\blue0;}\cf1 Red\cf0", "refuse"),
        ("color-plus", r"{\colortbl;\red+255\green0\blue0;}\cf1 Red\cf0", "refuse"),
    ]:
        path = directory / f"value-{name}.rtf"
        path.write_text(r"{\rtf1\ansi " + control + " Example}", encoding="ascii")
        for target in ("docx", "doc"):
            yield path, target, expected
