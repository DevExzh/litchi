//! Filter buttons on worksheet database ranges, collected during the worksheet pass.

use super::{LayoutIndex, TABLE_NAMESPACE};
use crate::advanced::sheet_features::{AutoFilter, parse_address};
use quick_xml::{encoding::Decoder, events::BytesStart, name::NamespaceResolver};
use std::collections::BTreeMap;

#[derive(Debug, Clone, Default)]
pub(super) struct Filters {
    sheets: BTreeMap<String, usize>,
    ranges: Vec<AutoFilter>,
}

impl Filters {
    pub(super) fn observe(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) {
        let get = |name| {
            crate::model::protection::optional_attribute_resolved(
                resolver,
                decoder,
                tag,
                TABLE_NAMESPACE.as_bytes(),
                name,
            )
            .ok()
            .flatten()
        };
        if get(b"display-filter-buttons").as_deref() == Some("true")
            && let Some((Some(owner), range)) =
                get(b"target-range-address").and_then(|s| parse_address(&s))
        {
            self.sheets.insert(owner, self.ranges.len());
            self.ranges.push(AutoFilter {
                name: get(b"name").unwrap_or_default(),
                range,
            });
        }
    }
}

impl LayoutIndex {
    /// The database range with filter buttons for a named sheet.
    pub fn auto_filter(&self, sheet: &str) -> Option<&AutoFilter> {
        let filters = self.filters.as_ref()?;
        filters.ranges.get(*filters.sheets.get(sheet)?)
    }
}
