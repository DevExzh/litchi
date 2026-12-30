//! Collect database ranges and visible filters while the worksheet reader visits them.

use super::{BytesStart, Decoder, LayoutIndex, NamespaceResolver, TABLE_NAMESPACE};
use crate::advanced::sheet_features::{Rect, parse_address};
use crate::model::protection::optional_attribute_resolved;

#[derive(Clone, Debug, Default)]
pub(super) struct Filters {
    buttons: std::collections::BTreeMap<String, (Option<Rect>, bool)>,
    named: Vec<(String, String, Rect)>,
}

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
        let Some((Some(owner), rect)) =
            get(b"target-range-address").and_then(|s| parse_address(&s))
        else {
            return;
        };
        if let Some(name) = get(b"name") {
            self.filters.named.push((name, owner.clone(), rect));
        }
        if matches!(
            get(b"display-filter-buttons").as_deref(),
            Some("true" | "1")
        ) {
            self.filters
                .buttons
                .entry(owner)
                .and_modify(|slot| *slot = (None, true))
                .or_insert((Some(rect), open));
        }
    }

    pub(crate) fn database_inputs(&self) -> &[(String, String, Rect)] {
        &self.filters.named
    }

    /// Whether any worksheet has filter buttons bound to a database range.
    pub fn has_auto_filter(&self) -> bool {
        !self.filters.buttons.is_empty()
    }

    /// Unique auto-filter rectangle and whether a range alone could omit
    /// settings (multiple ranges or child elements).
    pub fn auto_filter(&self, sheet: &str) -> (Option<Rect>, bool) {
        self.filters.buttons.get(sheet).copied().unwrap_or_default()
    }
}
