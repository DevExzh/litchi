//! Collect visible database ranges while the worksheet reader visits them.

use super::{BytesStart, Decoder, LayoutIndex, NamespaceResolver, TABLE_NAMESPACE};
use crate::advanced::sheet_features::{Rect, parse_address};
use crate::model::protection::optional_attribute_resolved;

pub(super) type Filters = std::collections::BTreeMap<String, (Option<Rect>, bool)>;

impl LayoutIndex {
    pub(super) fn index_filter(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        open: bool,
    ) {
        let get = |key| {
            optional_attribute_resolved(resolver, decoder, tag, TABLE_NAMESPACE.as_bytes(), key)
                .ok()
                .flatten()
        };
        if matches!(
            get(b"display-filter-buttons").as_deref(),
            Some("true" | "1")
        ) && let Some(address) = get(b"target-range-address")
            && let Some((Some(name), rect)) = parse_address(&address)
        {
            self.filters
                .entry(name)
                .and_modify(|slot| *slot = (None, true))
                .or_insert((Some(rect), open));
        }
    }

    /// Whether any worksheet has filter buttons bound to a database range.
    pub fn has_auto_filter(&self) -> bool {
        !self.filters.is_empty()
    }

    /// Unique auto-filter rectangle and whether a range alone could omit
    /// settings (multiple ranges or child elements).
    pub fn auto_filter(&self, sheet: &str) -> (Option<Rect>, bool) {
        self.filters.get(sheet).copied().unwrap_or_default()
    }
}
