//! Preferred widths and implicit grid widths on a DOC row.

use crate::parts::tap::{TableProperties, TableWidth, WidthType};

pub(super) fn twips(n: i16) -> TableWidth {
    TableWidth {
        width_type: WidthType::Twips,
        value: n,
    }
}

pub(super) fn width_is(tap: &TableProperties, column: Option<u8>, width: i16) -> bool {
    let (preferred, first, last) = match column {
        Some(i) => {
            let i = usize::from(i);
            (tap.cell_properties[i].preferred_width, i, i + 1)
        },
        None => (tap.preferred_width, 0, tap.cell_count),
    };
    if let Some(p) = preferred {
        return p == twips(width);
    }
    tap.cell_boundaries.get(last).is_some_and(|&edge| {
        // A table's derived total can differ slightly across rows due to
        // rounding. Explicit preferences and individual cells are exact.
        let actual = i32::from(edge) - i32::from(tap.cell_boundaries[first]);
        actual.abs_diff(i32::from(width)) <= if column.is_none() { 2 } else { 0 }
    })
}

pub(super) fn percentage(value: i16) -> TableWidth {
    TableWidth {
        width_type: WidthType::Percentage,
        value,
    }
}
