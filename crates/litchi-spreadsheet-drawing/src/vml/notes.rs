//! The boxes of a whole worksheet's notes, as converters and workbook
//! builders read and write them.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use litchi_opc::constants::relationship_type;
use litchi_opc::{OpcPackage, PackURI};

use super::{Limits, SHAPE_TYPE, contains, element_text, shapes};

const LAST_COLUMN: u32 = 16_383;
const LAST_ROW: u32 = 1_048_575;

/// How the box of one note is shown.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct NoteBox {
    /// Whether the box is always shown, not only while the pointer rests on
    /// the cell.
    pub visible: bool,
    /// Left column and pixel offset, top row and offset, right column and
    /// offset, bottom row and offset; `None` is Excel's default box.
    pub anchor: Option<[u32; 8]>,
}

/// The boxes of a worksheet's notes by zero-based row and column.
pub type NoteBoxes = BTreeMap<(u32, u32), NoteBox>;

/// The default place of a box, beside its cell.
fn beside(row: u32, column: u32) -> [u32; 8] {
    // A box at the edge of the grid moves back inside it.
    let left = (column + 1).min(LAST_COLUMN - 2);
    let top = row.min(LAST_ROW - 4);
    [left, 15, top, 2, left + 2, 31, top + 4, 1]
}

fn anchor(shape: &[u8]) -> Option<[u32; 8]> {
    let mut fields = element_text(shape, b"Anchor")?.split(',');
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
pub fn note_boxes(package: &OpcPackage, worksheet: &PackURI) -> NoteBoxes {
    let mut boxes = NoteBoxes::new();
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
        for shape in shapes {
            let Some(cell) = shape.note else { continue };
            let body = &xml[shape.span];
            let note = NoteBox {
                visible: contains(body, b"<x:Visible/>") || contains(body, b"<x:Visible>"),
                anchor: anchor(body),
            };
            boxes.insert(cell, note);
        }
    }
    boxes
}

/// A VML drawing with one box for each of `notes`, given as row, column and
/// whether the box is always shown. A note without a place in `boxes` takes
/// the default one.
#[must_use]
pub fn notes_drawing(
    notes: &mut dyn Iterator<Item = (u32, u32, bool)>,
    boxes: Option<&NoteBoxes>,
) -> String {
    let mut vml = format!(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>{SHAPE_TYPE}"
    );
    for (index, (row, column, visible)) in notes.enumerate() {
        let place = boxes.and_then(|boxes| boxes.get(&(row, column))?.anchor);
        let [left, x1, top, y1, right, x2, bottom, y2] =
            place.unwrap_or_else(|| beside(row, column));
        let (visibility, shown) = if visible {
            ("visible", "<x:Visible/>")
        } else {
            ("hidden", "")
        };
        let _ = write!(
            vml,
            "<v:shape id=\"_x0000_s{}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:{};visibility:{visibility}\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{left}, {x1}, {top}, {y1}, {right}, {x2}, {bottom}, {y2}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{column}</x:Column>{shown}</x:ClientData></v:shape>",
            1025 + index,
            index + 1,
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
        assert_eq!(beside(1, 0), [1, 15, 1, 2, 3, 31, 5, 1]);
        assert_eq!(
            beside(LAST_ROW, LAST_COLUMN),
            [16_381, 15, 1_048_571, 2, 16_383, 31, 1_048_575, 1]
        );
    }

    #[test]
    fn a_written_box_reads_back() {
        let note = NoteBox {
            visible: true,
            anchor: Some([3, 1, 2, 3, 9, 5, 20, 7]),
        };
        let boxes = NoteBoxes::from([((4, 2), note)]);
        let xml = notes_drawing(&mut [(4, 2, true)].into_iter(), Some(&boxes));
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
