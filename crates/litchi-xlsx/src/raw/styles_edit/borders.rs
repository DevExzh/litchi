//! Resolve the same requested edges for comparison and publication.

use super::{BorderChange, BorderEdge, BorderState, Document, Error, Result};
use crate::style::BorderSideChange;

// In the same order as border_edge_index and the native side slots.
const EDGES: [BorderEdge; 9] = [
    BorderEdge::Start,
    BorderEdge::End,
    BorderEdge::Left,
    BorderEdge::Right,
    BorderEdge::Top,
    BorderEdge::Bottom,
    BorderEdge::Diagonal,
    BorderEdge::Vertical,
    BorderEdge::Horizontal,
];

pub(super) fn sides<'a>(
    document: &Document,
    state: &BorderState,
    change: &'a BorderChange,
) -> Result<[(BorderEdge, Option<&'a BorderSideChange>); 9]> {
    resolve(
        change,
        std::array::from_fn(|i| state.sides[i].present),
        document.elements[0].strict_spreadsheetml,
    )
}

/// Comparison and publication must visit every existing spelling of an edge.
/// The dialect matters only when neither spelling is present yet.
pub(crate) fn resolve(
    change: &BorderChange,
    present: [bool; 4],
    strict: bool,
) -> Result<[(BorderEdge, Option<&BorderSideChange>); 9]> {
    let mut sides = EDGES.map(|edge| (edge, change.side_change(edge)));
    // Excel accepts both vocabularies. Preserve the names already in use
    // and follow the stylesheet namespace for a newly created side.
    for (logical, physical) in [(0, 2), (1, 3)] {
        let (a, b) = (sides[logical].1, sides[physical].1);
        if a.is_some() && b.is_some() {
            return Err(Error::Unsupported {
                feature: "a border edge was specified by both its physical and logical names",
            });
        }
        let has_logical = present[logical];
        let has_physical = present[physical];
        sides[logical].1 = if has_logical || (!has_physical && strict) {
            a.or(b)
        } else {
            None
        };
        sides[physical].1 = if has_physical || (!has_logical && !strict) {
            b.or(a)
        } else {
            None
        };
    }
    Ok(sides)
}

/// A diagonal needs a direction as well as a line to survive an Excel save.
pub(super) fn diagonal_down(state: &BorderState, change: &BorderChange) -> Option<Option<bool>> {
    if state.diagonal_up != Some(true)
        && state.diagonal_down != Some(true)
        && change.diagonal_up_change().is_none()
        && change.diagonal_down_change().is_none()
        && state.sides[6].line.is_none()
        && let Some(side) = change.side_change(BorderEdge::Diagonal)
        && side.whole_change().is_none()
        && side.line_change().is_none()
        && side.color_change().flatten().is_some()
    {
        return Some(Some(true));
    }
    change.diagonal_down_change()
}
