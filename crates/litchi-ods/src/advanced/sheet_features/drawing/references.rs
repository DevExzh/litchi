//! Reclaim only automatic styles whose last drawing reference was replaced.

use super::{STYLE, Span, Splice, descendants, fields, is_element, tag_parts};
use crate::advanced::sheet_features::{LITCHI_SHAPE_STYLE, automatic_styles};
use std::collections::BTreeMap;

#[derive(Default)]
pub(super) struct References(BTreeMap<String, usize>);

impl References {
    pub(super) fn count(xml: &str, spans: &[Span]) -> Self {
        let mut counts = Self::default();
        if !xml.contains("Litchi_") {
            return counts;
        }
        for span in spans {
            let raw = &xml[span.start..span.tag_end];
            if raw.contains("style-name")
                && let Ok((_, attributes, _)) = tag_parts(raw)
            {
                for (key, name) in attributes {
                    if key.ends_with("style-name")
                        && ["Litchi_Drawing_", LITCHI_SHAPE_STYLE]
                            .iter()
                            .any(|prefix| {
                                name.strip_prefix(prefix)
                                    .is_some_and(|suffix| suffix.parse::<usize>().is_ok())
                            })
                    {
                        *counts.0.entry(name).or_default() += 1;
                    }
                }
            }
        }
        counts
    }

    pub(super) fn contains(&self, name: &str) -> bool {
        self.0.contains_key(name)
    }

    pub(super) fn release(&mut self, xml: &str, spans: &[Span], i: usize, key: &str) {
        if !self.0.is_empty()
            && let Ok(Some(name)) = fields::read(xml, spans, i, key)
            && let Some(n) = self.0.get_mut(&name)
        {
            *n = n.saturating_sub(1);
        }
    }

    pub(super) fn prune(&self, xml: &str, spans: &[Span], edits: &mut Vec<Splice>, removing: bool) {
        if !self.0.values().any(|&n| n == 0) {
            return;
        }
        let Some(container) = automatic_styles(xml, spans).0 else {
            return;
        };
        let before = edits.len();
        let mut keep_container = !removing;
        for (i, span) in descendants(spans, container).filter(|(_, s)| s.parent == Some(container))
        {
            if is_element(span, STYLE, "style")
                && let Ok(Some(name)) = fields::read(xml, spans, i, "style:name")
                && self.0.get(&name) == Some(&0)
                && matches!(
                    fields::read(xml, spans, i, "style:family")
                        .ok()
                        .flatten()
                        .as_deref(),
                    Some("graphic" | "paragraph" | "text")
                )
            {
                edits.push((span.start..span.end, Vec::new()));
            } else {
                keep_container = true;
            }
        }
        if !keep_container && edits.len() > before {
            edits.truncate(before);
            let span = &spans[container];
            edits.push((span.start..span.end, Vec::new()));
        }
    }
}
