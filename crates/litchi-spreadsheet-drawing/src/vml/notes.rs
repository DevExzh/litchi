//! The boxes of a whole worksheet's notes, as converters and workbook
//! builders read and write them.

use std::fmt::Write as _;

use litchi_opc::constants::relationship_type;
use litchi_opc::{OpcPackage, PackURI};

use super::{Limits, SHAPE_TYPE, contains, find, shapes};

const LAST_COLUMN: u32 = 16_383;
const LAST_ROW: u32 = 1_048_575;

/// How the box of one note is shown.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct NoteBox {
    /// Zero-based row of the note's cell.
    pub row: u32,
    /// Zero-based column of the note's cell.
    pub column: u32,
    /// Whether the box is always shown, not only while the pointer rests on
    /// the cell.
    pub visible: bool,
    /// Left column and pixel offset, top row and offset, right column and
    /// offset, bottom row and offset; `None` is Excel's default box.
    pub anchor: Option<[u32; 8]>,
}

impl NoteBox {
    /// A hidden box in the default place beside its cell.
    #[must_use]
    pub const fn new(row: u32, column: u32) -> Self {
        Self {
            row,
            column,
            visible: false,
            anchor: None,
        }
    }

    fn placed(&self) -> [u32; 8] {
        self.anchor.unwrap_or_else(|| {
            // A box at the edge of the grid moves back inside it.
            let left = (self.column + 1).min(LAST_COLUMN - 2);
            let top = self.row.min(LAST_ROW - 4);
            [left, 15, top, 2, left + 2, 31, top + 4, 1]
        })
    }
}

fn anchor(shape: &[u8]) -> Option<[u32; 8]> {
    const OPEN: &[u8] = b"<x:Anchor>";
    let start = find(shape, OPEN, 0)? + OPEN.len();
    let end = find(shape, b"</x:Anchor>", start)?;
    let mut fields = std::str::from_utf8(&shape[start..end]).ok()?.split(',');
    let mut anchor = [0; 8];
    for value in &mut anchor {
        *value = fields.next()?.trim().parse().ok()?;
    }
    let [left, x1, top, y1, right, x2, bottom, y2] = anchor;
    (fields.next().is_none()
        && right <= LAST_COLUMN
        && bottom <= LAST_ROW
        && (left, x1) < (right, x2)
        && (top, y1) < (bottom, y2))
        .then_some(anchor)
}

/// The note boxes of `worksheet`. A VML drawing that cannot be read has
/// none: its notes keep their text and take the default box.
#[must_use]
pub fn note_boxes(package: &OpcPackage, worksheet: &PackURI) -> Vec<NoteBox> {
    let mut boxes = Vec::new();
    let Ok(part) = package.get_part(worksheet) else {
        return boxes;
    };
    for relationship in part.rels().iter() {
        if relationship.is_external() || relationship.reltype() != relationship_type::VML_DRAWING {
            continue;
        }
        let Some(drawing) = relationship
            .target_partname()
            .ok()
            .and_then(|name| package.get_part(&name).ok())
        else {
            continue;
        };
        let xml = drawing.blob();
        let Ok(shapes) = shapes(xml, &Limits::DEFAULT) else {
            continue;
        };
        boxes.extend(shapes.into_iter().filter_map(|shape| {
            let (row, column) = shape.note?;
            let body = &xml[shape.span];
            Some(NoteBox {
                row,
                column,
                visible: contains(body, b"<x:Visible/>") || contains(body, b"<x:Visible>"),
                anchor: anchor(body),
            })
        }));
    }
    boxes
}

/// A VML drawing with one box per note.
#[must_use]
pub fn notes_drawing(notes: impl Iterator<Item = NoteBox>) -> String {
    let mut vml = format!(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>{SHAPE_TYPE}"
    );
    for (index, note) in notes.enumerate() {
        let [left, x1, top, y1, right, x2, bottom, y2] = note.placed();
        let (visibility, shown) = if note.visible {
            ("visible", "<x:Visible/>")
        } else {
            ("hidden", "")
        };
        let _ = write!(
            vml,
            "<v:shape id=\"_x0000_s{}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:{};visibility:{visibility}\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{left}, {x1}, {top}, {y1}, {right}, {x2}, {bottom}, {y2}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{}</x:Row><x:Column>{}</x:Column>{shown}</x:ClientData></v:shape>",
            1025 + index,
            index + 1,
            note.row,
            note.column,
        );
    }
    vml.push_str("</xml>");
    vml
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_default_box_stays_inside_the_grid() {
        assert_eq!(NoteBox::new(1, 0).placed(), [1, 15, 1, 2, 3, 31, 5, 1]);
        assert_eq!(
            NoteBox::new(LAST_ROW, LAST_COLUMN).placed(),
            [16_381, 15, 1_048_571, 2, 16_383, 31, 1_048_575, 1]
        );
    }

    #[test]
    fn a_written_box_reads_back() {
        let mut note = NoteBox::new(4, 2);
        note.anchor = Some([3, 1, 2, 3, 9, 5, 20, 7]);
        let xml = notes_drawing([note].into_iter());
        assert_eq!(anchor(xml.as_bytes()), note.anchor);
        for damaged in [
            "3, 1, 2",
            "3, 1, 2, 3, 2, 5, 20, 7",
            "a, 1, 2, 3, 9, 5, 20, 7",
        ] {
            let xml = xml.replace("3, 1, 2, 3, 9, 5, 20, 7", damaged);
            assert_eq!(anchor(xml.as_bytes()), None, "{damaged}");
        }
    }
}
