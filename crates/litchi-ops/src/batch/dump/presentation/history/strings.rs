//! Decoded strings retained while the media reader checks an append.
//! XML escaping and the number of bytes in the source slide are irrelevant.
use super::{BatchItem, Grid, property};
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
    + 1;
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

fn digits(value: i64) -> usize {
    value.unsigned_abs().checked_ilog10().unwrap_or(0) as usize + 1 + usize::from(value < 0)
}

fn emu(text: &str) -> i64 {
    Length::parse_in(text, LengthContext::Emu)
        .map_or(litchi_drawingml::coordinate::MAX_EMU, |l| l.emu())
}

fn grid(item: &BatchItem<'_>, id: usize) -> usize {
    let data = property(item, "data").unwrap_or_default();
    let mut rows = 0;
    let mut cols = 0;
    let mut bytes = FRAME + digits(id as i64);
    for row in data.split(';') {
        rows += 1;
        for cell in row.split(',') {
            cols += usize::from(rows == 1);
            bytes += CELL + cell.len() + if cell.is_empty() { MARK } else { 0 };
        }
    }
    let mut width = 0;
    if let Some(widths) = property(item, "colWidths") {
        for value in widths.split([',', ';']) {
            let w = emu(value);
            width += w;
            bytes += COLUMN + digits(w);
        }
    } else {
        width = property(item, "width").map_or(8_229_600, emu);
        bytes += cols * (COLUMN + digits(width));
    }
    let height = property(item, "rowHeight").map(emu);
    let total = height.map_or_else(
        || property(item, "height").map_or(370_840 * rows, emu),
        |h| h * rows,
    );
    bytes += rows as usize * (ROW + digits(total / rows)) + digits(total) + digits(width);
    bytes += digits(property(item, "x").map_or(457_200, emu))
        + digits(property(item, "y").map_or(1_600_200, emu))
        + property(item, "name").map_or("Table 10000".len(), str::len);
    if let Some(style) = property(item, "style") {
        bytes += names(&[], &["tableStyleId"], &[]) + style.len();
    }
    if let Some(props) = &item.props {
        for (key, value) in props.iter() {
            if matches!(value, crate::PropValue::Bool(true)) {
                // bandedRows and bandedCols become bandRow and bandCol.
                bytes += if key.as_str().starts_with("banded") {
                    7
                } else {
                    key.as_str().len()
                } + 1;
            }
        }
    }
    bytes
}

// Common box properties map directly to the native text-shape fragment.
// For optional formats reserve their subtrees, including repeated marks
// when a text replacement creates additional paragraphs.
fn drawing(item: &BatchItem<'_>, id: usize) -> usize {
    let shape = item.kind.as_deref() == Some("shape");
    let mut bytes = match item.kind.as_deref() {
        Some("shape" | "group" | "connector" | "picture") => BOX + digits(id as i64),
        Some("paragraph" | "run") => 4 * MARK,
        _ => 0,
    };
    let mut format = 0;
    let mut breaks = 0;
    if let Some(props) = &item.props {
        for (key, value) in props.iter() {
            let text = value.as_text().unwrap_or_default();
            match key.as_str() {
                "name" => bytes += text.len() + if shape { 0 } else { "name".len() },
                "x" | "y" | "width" | "height" => bytes += digits(emu(text)),
                "geometry" => bytes += text.len(),
                "text" => {
                    bytes += text.len();
                    breaks = text.matches(['\n', '\u{b}']).count();
                },
                "fill" if text == "none" => {},
                "alt" => bytes += "descr".len() + text.len(),
                // A picture payload lives in its own part.
                "wrap" | "layout" | "src" | "zorder" | "shapes" => {},
                "bold" | "italic" => format += names(&[], &["rPr"], &[]) + 2,
                "link" => format += 2 * (names(&[], &["hlinkClick", "rPr"], &["", "id"]) + 16),
                // A paint or effect can expand into nested drawing elements.
                // Reserve room for the effect and for each supplied stop.
                _ => format += 16 * MARK + 32 * text.len(),
            }
        }
    }
    if shape {
        if property(item, "text").is_none() {
            bytes += MARK + format;
        }
        if property(item, "name").is_none() {
            bytes += "Text Box 10000".len();
        }
        if property(item, "geometry").is_none() {
            bytes += "rect".len() + "txBox".len() + 1;
        }
        if property(item, "fill").is_none() {
            bytes += names(&[], &["schemeClr"], &[]) + 16;
        }
    }
    bytes
        .saturating_add(format)
        .saturating_add(breaks.saturating_mul(4 * MARK + format))
}

/// Every drawing append checks the slide *before* insertion. Neither a
/// description set nor animation timing runs that reader. Charge the
/// largest prefix, reserving each grid and its edits for selection.
pub(super) fn prefix(items: &[BatchItem<'_>], placeholders: usize, grids: &mut [Grid]) -> usize {
    let Some(last) = items.iter().rposition(|i| {
        matches!(
            i.kind.as_deref(),
            Some("shape" | "table" | "connector" | "group" | "picture")
        )
    }) else {
        return 0;
    };
    let mut grids = grids.iter_mut();
    let mut next = 0;
    // Each retained layout slot already has a shape when replay sets
    // its text. Reserve a full box for it, even for an empty placeholder.
    let mut bytes = SLIDE + placeholders * BOX;
    let mut id = 2 + placeholders;
    for (index, item) in items[..last].iter().enumerate() {
        if index < next {
            continue;
        }
        if item.kind.as_deref() == Some("table") {
            let Some(g) = grids.next() else { break };
            next = index + g.items;
            let mut strings = grid(item, id);
            for edit in &items[index + 1..next] {
                strings = strings
                    .saturating_add(drawing(edit, id).saturating_mul(super::targets(item, edit)));
            }
            g.edits.strings = strings;
        } else {
            bytes = bytes.saturating_add(drawing(item, id));
        }
        id += usize::from(item.kind.is_some() && index != 0);
    }
    bytes
}
