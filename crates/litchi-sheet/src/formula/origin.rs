//! The cell that the relative references of a worksheet rule count from.

use super::{Expr, MAX_COLUMN, MAX_ROW, Target};

/// The `(row, column)` a conditional format's relative references count
/// from: the smallest row and the smallest column over the first cells of all
/// its areas. Excel uses this corner of the enclosing box even when no area
/// holds it.
pub fn rule_origin(first_cells: impl IntoIterator<Item = (u32, u32)>) -> Option<(u32, u32)> {
    corner(&mut first_cells.into_iter())
}

// One compiled loop for every caller.
fn corner(cells: &mut dyn Iterator<Item = (u32, u32)>) -> Option<(u32, u32)> {
    let mut corner = cells.next()?;
    for (row, column) in cells {
        corner = (corner.0.min(row), corner.1.min(column));
    }
    Some(corner)
}

/// Restate a rule's formula for another origin: relative references move
/// with it and wrap around the edges of the sheet, as they do in Excel.
pub fn rebase(expr: &mut Expr, from: (u32, u32), to: (u32, u32)) {
    let moved = |value: u32, from: u32, to: u32, max: u32| {
        let size = i64::from(max) + 1;
        (i64::from(value) + i64::from(to) - i64::from(from)).rem_euclid(size) as u32
    };
    expr.walk_mut(&mut |node| {
        let Expr::Reference(reference) = node else {
            return;
        };
        let (cells, rows, columns) = match &mut reference.target {
            Target::Cell(a) => ([Some(a), None], true, true),
            Target::Area(a, b) => ([Some(a), Some(b)], true, true),
            Target::Rows(a, b) => ([Some(a), Some(b)], true, false),
            Target::Columns(a, b) => ([Some(a), Some(b)], false, true),
            Target::Error => return,
        };
        for cell in cells.into_iter().flatten() {
            if rows && !cell.row_absolute {
                cell.row = moved(cell.row, from.0, to.0, MAX_ROW);
            }
            if columns && !cell.column_absolute {
                cell.column = moved(cell.column, from.1, to.1, MAX_COLUMN);
            }
        }
    });
}

#[cfg(test)]
mod tests {
    use super::{rebase, rule_origin};
    use crate::formula::text;

    #[test]
    fn the_origin_is_the_corner_around_all_areas() {
        assert_eq!(rule_origin([(2, 1), (0, 5)]), Some((0, 1)));
        assert_eq!(rule_origin([]), None);
    }

    #[test]
    fn relative_references_follow_the_origin_and_wrap() {
        let mut expr = text::parse("B3+$B$3+SUM(C2:C$9)+A:A").unwrap();
        rebase(&mut expr, (2, 1), (0, 1));
        assert_eq!(text::print(&expr), "B1+$B$3+SUM(C1048576:C$9)+A:A");
    }
}
