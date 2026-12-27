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

/// The length that `item` gives, or what the writer uses without it.
#[inline(never)]
fn length(item: &BatchItem<'_>, name: &'static str, default: i64) -> i64 {
    property(item, name).map_or(default, emu)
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

/// The description, which a later command adds.
pub(super) fn description(item: &BatchItem<'_>) -> Size {
    let alt = property(item, "alt").unwrap_or_default();
    Size {
        strings: "descr".len() + alt.len(),
        bytes: r#" descr="""#.len() + super::attribute_bytes(alt),
    }
}

pub(super) fn grid(item: &BatchItem<'_>) -> Size {
    let data = property(item, "data").unwrap_or_default();
    let mut rows = 0;
    let mut cols = 0;
    // `values` occur in both sums.
    let mut strings = FRAME;
    let mut xml = FRAME_XML.len() + digits(99_999) + super::attribute_bytes(data) - data.len();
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
        width = length(item, "width", 8_229_600);
        values += cols * digits(width);
    }
    strings += cols * COLUMN + rows as usize * ROW;
    xml += cols * r#"<a:gridCol w=""/>"#.len() + rows as usize * r#"<a:tr h=""></a:tr>"#.len();
    // A height is never negative.
    let total = match length(item, "rowHeight", -1) {
        -1 => length(item, "height", 370_840 * rows),
        height => height * rows,
    };
    values += rows as usize * digits(total / rows) + digits(total) + digits(width);
    values += digits(length(item, "x", 457_200)) + digits(length(item, "y", 1_600_200));
    let name = property(item, "name").unwrap_or("Table 10000");
    strings += name.len();
    xml += super::attribute_bytes(name);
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
            if key.as_str() == "src" {
                continue;
            }
            let size = super::attribute_bytes(text);
            match key.as_str() {
                "text" => {
                    once += size;
                    lines = 1 + text.bytes().filter(|&b| matches!(b, b'\n' | 11)).count();
                },
                "layout" | "shapes" | "zorder" => {},
                "alt" | "from" | "to" | "fromIdx" | "toIdx" | "crop" | "brightness"
                | "contrast" | "opacity" | "type" | "startArrow" | "endArrow" => {
                    once += elements(2) + size
                },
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
                // Even one attribute can create a new rPr or pPr. A cell
                // selector pays for its qualified name in every target.
                "bold" | "italic" | "size" | "underline" | "strike" | "spacing" | "kern"
                | "cap" | "lang" | "align" | "indent" | "marginLeft" | "marginRight"
                | "direction" => copied += names(&[], &["rPr"], &[]) + 12 + size,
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
        } else if item.kind.is_some() {
            once += BOX;
            self.copied = 0;
        } else if copied == 0 && lines != 0 {
            copied = self.copied;
        }
        once.saturating_add(lines.saturating_mul(LINE))
            .saturating_add(copied.saturating_mul(1 + 2 * lines))
    }
}
