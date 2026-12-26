//! Which rows and columns of a table its style formats apart.

use super::dom::Node;

const FIRST_ROW: u16 = 0x20;
const LAST_ROW: u16 = 0x40;
const FIRST_COLUMN: u16 = 0x80;
const LAST_COLUMN: u16 = 0x100;
const NO_ROW_BANDS: u16 = 0x200;
const NO_COLUMN_BANDS: u16 = 0x400;
/// The bits of the band switches that a style mask and a look share.
const BANDS: u16 = NO_ROW_BANDS | NO_COLUMN_BANDS;
const WHOLE: u16 = 1;

/// The parts of a table that `style` formats apart.
pub(super) fn parts(style: Node<'_>) -> u16 {
    style.children_named("tblStylePr").fold(0, |parts, part| {
        parts
            | match part.attr("type") {
                Some("firstRow") => FIRST_ROW,
                Some("lastRow") => LAST_ROW,
                Some("firstCol") => FIRST_COLUMN,
                Some("lastCol") => LAST_COLUMN,
                Some("band1Horz" | "band2Horz") => NO_ROW_BANDS,
                Some("band1Vert" | "band2Vert") => NO_COLUMN_BANDS,
                Some("neCell") => corner(FIRST_ROW, LAST_COLUMN),
                Some("nwCell") => corner(FIRST_ROW, FIRST_COLUMN),
                Some("seCell") => corner(LAST_ROW, LAST_COLUMN),
                Some("swCell") => corner(LAST_ROW, FIRST_COLUMN),
                _ => WHOLE,
            }
    })
}

/// A bit of its own for the corner of a row and a column.
const fn corner(row: u16, column: u16) -> u16 {
    match (row == FIRST_ROW, column == FIRST_COLUMN) {
        (true, true) => 0x1000,
        (true, false) => 0x2000,
        (false, true) => 0x4000,
        (false, false) => 0x8000,
    }
}

/// The parts that the table with these properties shows.
pub(super) fn shown(properties: Option<Node<'_>>) -> u16 {
    // Word shows the first row, the first column and row bands by default.
    let mut look = FIRST_ROW | FIRST_COLUMN | NO_COLUMN_BANDS;
    if let Some(node) = properties.and_then(|node| node.child("tblLook")) {
        if let Some(value) = node
            .attr("val")
            .and_then(|value| u16::from_str_radix(value, 16).ok())
        {
            look = value;
        }
        for (name, bit) in [
            ("firstRow", FIRST_ROW),
            ("lastRow", LAST_ROW),
            ("firstColumn", FIRST_COLUMN),
            ("lastColumn", LAST_COLUMN),
            ("noHBand", NO_ROW_BANDS),
            ("noVBand", NO_COLUMN_BANDS),
        ] {
            match node.attr(name) {
                Some("1" | "true" | "on") => look |= bit,
                Some(_) => look &= !bit,
                None => {},
            }
        }
    }
    let mut shown = WHOLE | (look & (FIRST_ROW | LAST_ROW | FIRST_COLUMN | LAST_COLUMN));
    shown |= !look & BANDS;
    for (row, column) in [
        (FIRST_ROW, FIRST_COLUMN),
        (FIRST_ROW, LAST_COLUMN),
        (LAST_ROW, FIRST_COLUMN),
        (LAST_ROW, LAST_COLUMN),
    ] {
        if look & row != 0 && look & column != 0 {
            shown |= corner(row, column);
        }
    }
    shown
}

#[cfg(test)]
mod tests {
    use super::super::dom;
    use super::{parts, shown};

    fn shows(style: &str, look: &str) -> bool {
        let xml = format!("<root><style>{style}</style><tblPr>{look}</tblPr></root>");
        let tree = dom::parse(xml.as_bytes()).unwrap();
        let root = tree.root();
        parts(root.child("style").unwrap()) & shown(root.child("tblPr")) != 0
    }

    #[test]
    fn a_table_shows_the_parts_that_its_look_switches_on() {
        let first = r#"<tblStylePr type="firstRow"/>"#;
        let bands = r#"<tblStylePr type="band1Vert"/>"#;
        let corner = r#"<tblStylePr type="seCell"/>"#;
        for (style, look, expected) in [
            ("", r#"<tblLook val="01E0"/>"#, false),
            (first, "", true),
            (bands, "", false),
            (first, r#"<tblLook val="0000"/>"#, false),
            (first, r#"<tblLook val="0600"/>"#, false),
            (first, r#"<tblLook val="0020"/>"#, true),
            (first, r#"<tblLook val="0020" firstRow="0"/>"#, false),
            (first, r#"<tblLook firstRow="1"/>"#, true),
            (bands, r#"<tblLook val="0400"/>"#, false),
            (bands, r#"<tblLook val="0000"/>"#, true),
            (corner, r#"<tblLook val="0140"/>"#, true),
            (corner, r#"<tblLook val="0100"/>"#, false),
        ] {
            assert_eq!(shows(style, look), expected, "{style} {look}");
        }
    }
}
