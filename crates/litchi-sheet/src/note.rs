//! Addressing a legacy worksheet note and its VML box.

use crate::Cell;
use std::ops::Range;

/// Parse a same-sheet note anchor in the form returned by the Excel adapters.
/// The worksheet name and the A1 cell must both be exact.
#[must_use]
pub fn anchor(text: &str, sheet: &str) -> Option<Cell> {
    let address = text
        .strip_prefix('/')?
        .strip_prefix(sheet)?
        .strip_prefix('/')?;
    let cell = Cell::from_a1(address).ok()?;
    (cell.a1() == address).then_some(cell)
}

/// Retarget the unique VML note box at `from`, leaving its appearance and
/// position on the page unchanged. The iterator supplies physical shape spans
/// and their zero-based note coordinates from the owning worksheet reader.
///
/// Returns `None` for an ambiguous location, an occupied destination or
/// markup outside the supported Excel client-data spelling.
#[must_use]
pub fn retarget_vml(
    bytes: &[u8],
    shapes: impl Iterator<Item = (Range<usize>, Option<(u32, u32)>)>,
    from: Cell,
    to: Cell,
) -> Option<Vec<u8>> {
    let at = |cell: Cell| Some((cell.row().get(), cell.column().get()));
    let mut span = None;
    for (range, note) in shapes {
        if note == at(to) || (note == at(from) && span.replace(range).is_some()) {
            return None;
        }
    }
    rewrite_box(bytes, span?, from, to)
}

// Share the XML splice between single-note moves and the one-box slices
// supplied by worksheet permutations, regardless of the shape iterator.
#[inline(never)]
fn rewrite_box(bytes: &[u8], span: Range<usize>, from: Cell, to: Cell) -> Option<Vec<u8>> {
    let xml = std::str::from_utf8(bytes).ok()?;
    let body = xml.get(span.clone())?;
    if xml.contains("<!") || body.matches("<x:ClientData").count() != 1 {
        return None;
    }
    let (_, data) = body.split_once("<x:ClientData")?;
    let (data, _) = data.split_once("</x:ClientData>")?;
    let mut updated = body.to_owned();
    for (field, old, new) in [
        ("Row", from.row().get(), to.row().get()),
        ("Column", from.column().get(), to.column().get()),
    ] {
        let tag = format!("<x:{field}>");
        let original = format!("{tag}{old}</x:{field}>");
        if body.matches(&tag).count() != 1 || !data.contains(&original) {
            return None;
        }
        updated = updated.replacen(&original, &format!("{tag}{new}</x:{field}>"), 1);
    }
    let mut result = bytes.to_vec();
    result.splice(span, updated.into_bytes());
    Some(result)
}
