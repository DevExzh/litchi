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
    if xml.as_bytes().windows(2).any(|w| w == b"<!") {
        return None;
    }
    let unique = |tag: &str| {
        let mut hits = body
            .match_indices('<')
            .filter(|(i, _)| body[*i..].starts_with(tag));
        let at = hits.next()?.0;
        hits.next().is_none().then_some(at + tag.len())
    };
    let start = unique("<x:ClientData")?;
    let end = body[start..]
        .match_indices('<')
        .find(|(i, _)| body[start + *i..].starts_with("</x:ClientData>"))?
        .0
        + start;
    let field = |open: &str, close: &str, old: u32, new: u32| {
        let at = unique(open)?;
        let value = old.to_string();
        let after = at + value.len();
        if at < start
            || !body.get(at..end)?.starts_with(&value)
            || !body.get(after..end)?.starts_with(close)
        {
            return None;
        }
        Some((span.start + at..span.start + after, new))
    };
    let mut fields = [
        field("<x:Row>", "</x:Row>", from.row().get(), to.row().get())?,
        field(
            "<x:Column>",
            "</x:Column>",
            from.column().get(),
            to.column().get(),
        )?,
    ];
    if fields[0].0.start > fields[1].0.start {
        fields.swap(0, 1);
    }
    // Copy each byte outside the two coordinates once, even for a large box.
    let mut out = Vec::with_capacity(bytes.len() + 16);
    let mut pos = 0;
    for (range, value) in fields {
        out.extend_from_slice(&bytes[pos..range.start]);
        out.extend_from_slice(value.to_string().as_bytes());
        pos = range.end;
    }
    out.extend_from_slice(&bytes[pos..]);
    Some(out)
}
