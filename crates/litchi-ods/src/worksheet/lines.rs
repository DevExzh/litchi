//! Collect physical worksheet lines from either XML events or source spans.

/// Positions are monotonically increasing start offsets or span indices.
/// The parent of a row may be the table itself or a row container reached
/// from it. A column container cannot own a row, and vice versa.
#[derive(Default)]
pub(crate) struct Lines {
    parents: Vec<usize>,
    rows: bool,
}

impl Lines {
    pub(crate) fn new(table: usize, rows: bool) -> Self {
        Self {
            parents: vec![table],
            rows,
        }
    }

    /// Visit a table-namespace element in document order. Only containers
    /// enter the stack. Unknown elements never make descendants addressable.
    pub(crate) fn visit(&mut self, parent: Option<usize>, index: usize, local: &[u8]) -> bool {
        let Some(parent) = parent else { return false };
        while self.parents.last().is_some_and(|&p| p > parent) {
            self.parents.pop();
        }
        if self.parents.last() != Some(&parent) {
            return false;
        }
        match (self.rows, local) {
            (true, b"table-row") | (false, b"table-column") => return true,
            (true, b"table-row-group" | b"table-header-rows" | b"table-rows")
            | (false, b"table-column-group" | b"table-header-columns" | b"table-columns") => {
                self.parents.push(index)
            },
            _ => {},
        }
        false
    }
}
