//! DrawingML merge rectangles are defined by the two spans at their origin.

use super::Merge;

impl Merge {
    pub(crate) const PLAIN: Self = Self {
        grid_span: 1,
        row_span: 1,
        h_merge: false,
        v_merge: false,
    };

    /// PowerPoint repeats the spans along the leading edges. Outside the
    /// rectangle a released cell has no merge attributes.
    pub(crate) fn marker(self, x: u32, y: u32) -> Self {
        let inside = x < self.grid_span && y < self.row_span;
        Self {
            grid_span: if inside && x == 0 { self.grid_span } else { 1 },
            row_span: if inside && y == 0 { self.row_span } else { 1 },
            h_merge: inside && x != 0,
            v_merge: inside && y != 0,
        }
    }

    pub(crate) fn accepts(self, x: u32, y: u32, actual: Self) -> bool {
        let expected = self.marker(x, y);
        if !expected.h_merge && !expected.v_merge {
            return actual == expected;
        }
        // LibreOffice omits the repeated spans or sets them to one. Some
        // producers mark even the leading edges as covered on both axes.
        let both = self.grid_span > 1 && self.row_span > 1 && actual.h_merge && actual.v_merge;
        (both || (actual.h_merge == expected.h_merge && actual.v_merge == expected.v_merge))
            && (actual.grid_span == 1 || actual.grid_span == expected.grid_span)
            && (actual.row_span == 1 || actual.row_span == expected.row_span)
    }

    /// Visit each rectangle once. A cell with no continuation flags can
    /// still be claimed by an earlier anchor on a damaged slide.
    pub(crate) fn visit_rectangles(
        rows: usize,
        columns: usize,
        read: &dyn Fn(usize, usize) -> Option<Self>,
        visit: &mut dyn FnMut(usize, usize, Self) -> Option<()>,
    ) -> Option<()> {
        // Each column remembers the first row free of an earlier rectangle.
        let mut until = vec![0; columns];
        for r in 0..rows {
            for c in 0..columns {
                if until[c] > r {
                    continue;
                }
                let anchor = read(r, c)?;
                if anchor == Self::PLAIN {
                    continue;
                }
                let width = anchor.grid_span as usize;
                let height = anchor.row_span as usize;
                if anchor.h_merge
                    || anchor.v_merge
                    || width == 0
                    || height == 0
                    || width > columns - c
                    || height > rows - r
                    || until[c..c + width].iter().any(|&end| end > r)
                {
                    return None;
                }
                until[c..c + width].fill(r + height);
                for y in 0..anchor.row_span {
                    for x in 0..anchor.grid_span {
                        if !anchor.accepts(x, y, read(r + y as usize, c + x as usize)?) {
                            return None;
                        }
                    }
                }
                visit(r, c, anchor)?;
            }
        }
        Some(())
    }
}
