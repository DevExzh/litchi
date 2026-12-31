//! Check inner tables and their anchors after an exact text splice.

use super::Overrides;

pub(super) fn nested_matches(
    a: &crate::Cell<'_>,
    b: &crate::Cell<'_>,
    overrides: &Overrides<'_>,
) -> bool {
    let mut tables = a.nested_tables().iter().zip(b.nested_tables());
    a.nested_tables().len() == b.nested_tables().len()
        && tables.all(|(a, b)| {
            a.text_offset == b.text_offset
                && a.table.row_count() == b.table.row_count()
                && a.table
                    .rows()
                    .iter()
                    .zip(b.table.rows())
                    .enumerate()
                    .all(|(r, (xrow, b))| {
                        let Some(row) = a.table.inner_rows.get(r) else {
                            return false;
                        };
                        let a = xrow;
                        a.cell_count() == b.cell_count()
                            && a.cells()
                                .iter()
                                .zip(b.cells())
                                .enumerate()
                                .all(|(i, (x, y))| {
                                    let changed = row
                                        .cells
                                        .get(i)
                                        .and_then(|s| s.terminator)
                                        .and_then(|k| overrides.nested.get(&k))
                                        .copied();
                                    y.text() == changed.unwrap_or_else(|| x.text())
                                        && (changed.is_some() || x.paragraphs() == y.paragraphs())
                                        && x.layout() == y.layout()
                                        && x.borders() == y.borders()
                                        && x.shading() == y.shading()
                                        && x.merge() == y.merge()
                                        && x.right_boundary() == y.right_boundary()
                                        && nested_matches(x, y, overrides)
                                })
                    })
        })
}
