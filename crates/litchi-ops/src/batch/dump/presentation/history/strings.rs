//! Decoded strings retained while the media reader checks an append.
//! XML escaping and the number of bytes in the source slide are irrelevant.
use super::{BatchItem, property};
use crate::value::{Length, LengthContext};
use litchi_pptx::media_parts::strings::{CELL, names};

// Attribute names are unqualified. The root group has id="1" and name="".
const IDENTITY: usize = "id".len() + "name".len();
const BOUNDS: usize = "x".len() + "y".len() + "cx".len() + "cy".len();
const SLIDE: usize = names(
    &[
        "",
        "sld",
        "cSld",
        "spTree",
        "nvGrpSpPr",
        "cNvPr",
        "cNvGrpSpPr",
        "nvPr",
        "grpSpPr",
        "clrMapOvr",
    ],
    &["", "masterClrMapping"],
    &[""],
) + IDENTITY
    + 1
    // The writer names a slide after its identity, which starts at 256.
    + "name".len()
    + "Slide 100000".len();
const FRAME: usize = names(
    &[
        "",
        "graphicFrame",
        "nvGraphicFramePr",
        "cNvPr",
        "cNvGraphicFramePr",
        "nvPr",
        "xfrm",
    ],
    &[
        "",
        "off",
        "ext",
        "graphic",
        "graphicData",
        "tbl",
        "tblPr",
        "tblGrid",
    ],
    &[],
) + IDENTITY
    + BOUNDS
    + "uri".len()
    + "http://schemas.openxmlformats.org/drawingml/2006/table".len();
const ROW: usize = names(&[], &["tr"], &[]) + "h".len();
const COLUMN: usize = names(&[], &["gridCol"], &[]) + "w".len();
const MARK: usize = names(&[], &["endParaRPr"], &[]);
const BOX: usize = names(
    &[
        "", "sp", "nvSpPr", "cNvPr", "cNvSpPr", "nvPr", "spPr", "txBody",
    ],
    &[
        "", "xfrm", "off", "ext", "prstGeom", "avLst", "noFill", "bodyPr", "lstStyle", "p", "r",
        "t",
    ],
    &[],
) + IDENTITY
    + BOUNDS
    + "prst".len()
    + "wrap".len()
    + "square".len();

pub(super) fn digits(value: i64) -> usize {
    value.unsigned_abs().checked_ilog10().unwrap_or(0) as usize + 1 + usize::from(value < 0)
}

fn emu(text: &str) -> i64 {
    Length::parse_in(text, LengthContext::Emu)
        .map_or(litchi_drawingml::coordinate::MAX_EMU, |l| l.emu())
}

/// The frame of a table with all names and no other values.
const FRAME_XML: &str = r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvGraphicFramePr><p:cNvPr id="" name=""/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="" y=""/><a:ext cx="" cy=""/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid></a:tblGrid></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#;
const CELL_XML: &str = "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t></a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>";

/// What the table writer emits for a grid.
pub(super) struct Size {
    /// Decoded strings without the digits of the identity.
    pub(super) strings: usize,
    pub(super) bytes: usize,
}

fn escaped(value: &str) -> usize {
    litchi_drawingml::lexical::escape_attribute(value).len()
}

/// The description, which a later command adds.
pub(super) fn description(item: &BatchItem<'_>) -> Size {
    let alt = property(item, "alt").unwrap_or_default();
    Size {
        strings: "descr".len() + alt.len(),
        bytes: r#" descr="""#.len() + escaped(alt),
    }
}

pub(super) fn grid(item: &BatchItem<'_>) -> Size {
    let data = property(item, "data").unwrap_or_default();
    let mut rows = 0;
    let mut cols = 0;
    // `values` occur in both sums.
    let mut strings = FRAME;
    let mut xml = FRAME_XML.len() + digits(99_999);
    let mut values = 0;
    for row in data.split(';') {
        rows += 1;
        for cell in row.split(',') {
            cols += usize::from(rows == 1);
            strings += CELL;
            xml += CELL_XML.len();
            if cell.is_empty() {
                strings += MARK;
                xml += "<a:endParaRPr/>".len();
            }
            values += cell.len();
            for b in cell.bytes() {
                xml += match b {
                    b'&' => 4,
                    b'<' | b'>' => 3,
                    b'"' | b'\'' => 5,
                    _ => 0,
                };
            }
        }
    }
    let mut width = 0;
    if let Some(widths) = property(item, "colWidths") {
        for value in widths.split([',', ';']) {
            let w = emu(value);
            width += w;
            values += digits(w);
        }
    } else {
        width = property(item, "width").map_or(8_229_600, emu);
        values += cols * digits(width);
    }
    strings += cols * COLUMN + rows as usize * ROW;
    xml += cols * r#"<a:gridCol w=""/>"#.len() + rows as usize * r#"<a:tr h=""></a:tr>"#.len();
    let height = property(item, "rowHeight").map(emu);
    let total = height.map_or_else(
        || property(item, "height").map_or(370_840 * rows, emu),
        |h| h * rows,
    );
    values += rows as usize * digits(total / rows) + digits(total) + digits(width);
    values += digits(property(item, "x").map_or(457_200, emu))
        + digits(property(item, "y").map_or(1_600_200, emu));
    let name = property(item, "name").unwrap_or("Table 10000");
    strings += name.len();
    xml += escaped(name);
    if let Some(style) = property(item, "style") {
        strings += names(&[], &["tableStyleId"], &[]);
        xml += "></a:tblPr><a:tableStyleId></a:tableStyleId>".len() - "/>".len();
        values += style.len();
    }
    for (key, value) in item.props.iter().flat_map(crate::Props::iter) {
        if matches!(value, crate::PropValue::Bool(true)) {
            // bandedRows and bandedCols become bandRow and bandCol.
            values += if key.as_str().starts_with("banded") {
                7
            } else {
                key.as_str().len()
            } + 1;
            xml += r#" ="""#.len();
        }
    }
    Size {
        strings: strings + values,
        bytes: xml + values,
    }
}

/// `n` markup elements with short names. Their declarations and the few
/// characters of their fixed attributes fit in the reserve.
const fn elements(n: usize) -> usize {
    n * (names(&[], &["prstTxWarp"], &[]) + 16)
}

/// The paragraph and run markup of one line or line segment: both runs, the
/// break between them and the end mark with their property elements.
const LINE: usize = names(
    &[],
    &["p", "pPr", "r", "rPr", "t", "br", "rPr", "endParaRPr"],
    &[],
);

/// The slide and its unfilled placeholders, which are smaller than a box
/// apart from their lock and their placeholder type.
pub(super) fn blank(placeholders: usize) -> usize {
    SLIDE + placeholders * (BOX + elements(4))
}

/// An upper bound of what each item adds to its slide, in decoded strings
/// as well as in XML bytes.
///
/// The writer emits a fixed box, each shape property once and the text line
/// by line. A line carries the run properties at most twice (on its run, and
/// on its end mark or the break before it) and the paragraph properties
/// once. A property writes a limited number of elements around its value;
/// only gradients, effects and guides write several per part of the value.
///
/// XML spells the name of an element twice, but the reader charges the
/// namespace of each: over 50 bytes, more than the tags and quotes around
/// the few attributes. Escaping adds at most five bytes per character.
#[derive(Default)]
pub(super) struct Bound {
    /// The text properties of the last box, which a later text repeats.
    copied: usize,
}

impl Bound {
    pub(super) fn item(&mut self, item: &BatchItem<'_>) -> usize {
        let (mut once, mut copied) = (0usize, 0usize);
        let mut lines = 0usize;
        for (key, value) in item.props.iter().flat_map(crate::Props::iter) {
            let text = value.as_text().unwrap_or_default();
            let mut size = text.len();
            let mut breaks = 1;
            for b in text.bytes() {
                match b {
                    b'\n' | b'\x0b' => breaks += 1,
                    b'&' | b'<' | b'>' | b'"' | b'\'' | b'\t' | b'\r' => size += 5,
                    _ => {},
                }
            }
            match key.as_str() {
                "text" => {
                    once += size;
                    lines = breaks;
                },
                "layout" => {},
                "name" | "x" | "y" | "width" | "height" => once += 24 + size,
                // A preset, and no path of its own.
                "geometry" if text.bytes().all(|b| b.is_ascii_alphanumeric()) => once += size,
                // Attributes of an element the box may lack.
                "wrap" | "valign" | "rotation" | "flipH" | "flipV" | "lineWidth" | "lineCap"
                | "lineAlign" | "cmpd" | "textDirection" | "columns" | "margin" | "miterLimit" => {
                    once += elements(2) + size;
                },
                "fill" | "line" | "lineJoin" | "lineDash" | "headEnd" | "tailEnd" | "autoFit" => {
                    once += elements(4) + size;
                },
                "adj" | "gradient" | "shadow" | "glow" | "softEdge" | "background"
                | "transition" => once += elements(24) + 256 * size,
                // Attributes of the run or paragraph properties.
                "bold" | "italic" | "size" | "underline" | "strike" | "spacing" | "kern"
                | "cap" | "lang" | "align" | "indent" | "marginLeft" | "marginRight"
                | "direction" => copied += 40 + size,
                "font" | "font.latin" | "font.ea" | "font.cs" => copied += elements(3) + 3 * size,
                "color" | "highlight" | "lineSpacing" | "spaceBefore" | "spaceAfter" => {
                    copied += elements(3) + size;
                },
                "link" | "tooltip" | "list" => copied += elements(5) + size,
                _ => copied += elements(24) + 256 * size,
            }
        }
        if item.kind.as_deref() == Some("shape") {
            once += BOX + elements(4);
            lines = lines.max(1);
            self.copied = copied;
        } else if copied == 0 {
            copied = self.copied;
        }
        once.saturating_add(lines.saturating_mul(LINE))
            .saturating_add(copied.saturating_mul(1 + 2 * lines))
    }
}
