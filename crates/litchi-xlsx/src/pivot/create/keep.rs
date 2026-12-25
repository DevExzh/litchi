//! What a changed report keeps of its stored form.

use std::collections::HashMap;

use crate::pivot::fields::{Field, Subtotal};

/// Empty for a new report.
#[derive(Default)]
pub(in crate::pivot) struct Keep {
    /// The stored fields by folded name.
    pub fields: HashMap<Box<str>, Kept>,
    pub measures: Vec<Measure>,
    /// Whether fields that come to an axis show subtotals.
    pub subtotal: Option<bool>,
    pub row_caption: Option<String>,
    pub col_caption: Option<String>,
    pub data_caption: Option<String>,
    /// The text of a report filter without a selection.
    pub all: Option<String>,
    /// Several measures without column fields have no heading of their own.
    pub headless: bool,
    /// The formats of the row and column captions and of the names and the
    /// selections of report filters, which show the filter buttons.
    pub heads: [Option<u32>; 4],
    /// The formats of the row labels by level.
    pub labels: Vec<Option<Label>>,
}

/// A field of the stored report.
pub(in crate::pivot) struct Kept {
    /// Its flags, without its items.
    pub field: Field,
    /// Its members in their stored order.
    pub members: Vec<Box<str>>,
}

/// The format of a row label.
pub(in crate::pivot) struct Label {
    pub style: u32,
    /// The folded name of its field.
    pub field: Box<str>,
    /// Whether it has no number format, so that it suits other fields.
    pub plain: bool,
}

/// A stored measure.
pub(in crate::pivot) struct Measure {
    /// The folded name of its field.
    pub field: Box<str>,
    pub subtotal: Subtotal,
    pub caption: Option<String>,
    pub number_format: Option<u32>,
    /// The format of its cells.
    pub style: Option<u32>,
}

impl Keep {
    /// The format of a row label, given that of the source cell.
    pub(super) fn label(&self, level: usize, field: &str, style: Option<u32>) -> Option<u32> {
        match self.labels.get(level) {
            Some(Some(label)) if *label.field == *field => Some(label.style),
            Some(Some(label)) if label.plain => style.or(Some(label.style)),
            _ => style,
        }
    }
}
