//! Cache the result for every style visited, including intermediate parents.

use super::{ParagraphProperties, TextProperties};
use crate::body::Style;
use std::borrow::Cow;

#[derive(Clone, Debug, Default)]
pub(in crate::body) struct Resolved {
    text: TextProperties<'static>,
    paragraph: ParagraphProperties<'static>,
    tabs: Option<u32>,
    has_text: bool,
    extended_text: bool,
    has_paragraph: bool,
}

impl Resolved {
    fn apply(&mut self, style: Style<'_>) {
        let data = style.data();
        if style.start_tag().contains(":master-page-name")
            && let Some(master) = style.attribute(super::Ns::Style, "master-page-name")
        {
            self.has_paragraph = true;
            self.paragraph.master = !master.is_empty();
        }
        if let Some((tag, p)) = style.property_tag(data.text.as_ref()) {
            self.has_text = true;
            self.text.overlay(tag, p, super::shared);
            // The extension block also exposes aliases of the Western font,
            // background and text position. Include inherited declarations.
            self.extended_text = !self.text.extra.is_empty()
                || self.text.fields[6..=9].iter().any(Option::is_some)
                || self.text.effects != super::TextEffects::default();
        }
        if let Some((tag, p)) = style.property_tag(data.paragraph.as_ref()) {
            self.has_paragraph = true;
            self.paragraph.overlay(tag, p, super::shared);
            if !matches!(style.tab_range(), Ok(None)) {
                self.tabs = Some(style.index);
            }
        }
    }
}

impl<'a> Style<'a> {
    #[inline(never)]
    fn effective(self) -> &'a Resolved {
        let slot = &self.data().effective;
        if let Some(value) = slot.get() {
            return value;
        }
        self.resolve_chain()
    }

    #[inline(never)]
    fn resolve_chain(self) -> &'a Resolved {
        let mut path = Vec::<Style<'_>>::new();
        let mut at = self;
        let mut base = Resolved::default();
        let mut seen = std::collections::HashSet::new();
        loop {
            if let Some(cached) = at.data().effective.get() {
                base = (**cached).clone();
                break;
            }
            // Short chains need no hash table.
            if path.len() == 8 {
                for entry in &path {
                    seen.insert(entry.index);
                }
            }
            let repeated = if path.len() < 8 {
                path.iter().any(|entry| entry.index == at.index)
            } else {
                !seen.insert(at.index)
            };
            if repeated {
                // Start the unwind with the cycle's own inherited declarations.
                // Each member then overrides them in nearest-parent order.
                for &style in path.iter().rev() {
                    base.apply(style);
                    if style.index == at.index {
                        break;
                    }
                }
                break;
            }
            path.push(at);
            let Some(parent) = at.parent_style() else {
                break;
            };
            at = parent;
        }
        for style in path.into_iter().skip(1).rev() {
            base.apply(style);
            let _ = style.data().effective.set(Box::new(base.clone()));
        }
        base.apply(self);
        self.data().effective.get_or_init(|| Box::new(base))
    }

    /// Borrow both cached groups for the lifetime of a property query.
    #[doc(hidden)]
    #[must_use]
    pub fn resolved_properties(
        self,
    ) -> (
        &'a ParagraphProperties<'static>,
        &'a TextProperties<'static>,
    ) {
        let value = self.effective();
        (&value.paragraph, &value.text)
    }

    /// Local character properties with missing values inherited from parents.
    #[must_use]
    pub fn inherited_text_properties(self) -> TextProperties<'a> {
        TextProperties {
            fields: Cow::Borrowed(&self.effective().text.fields),
            extra: Cow::Borrowed(&self.effective().text.extra),
            effects: self.effective().text.effects,
        }
    }

    /// Presence of paragraph, character and extended layout declarations.
    #[doc(hidden)]
    #[must_use]
    pub fn formatting_groups(self) -> (bool, bool, bool) {
        let v = self.effective();
        let layout = v.tabs.is_some()
            || !v.paragraph.edges.is_empty()
            || v.paragraph.fields[9].is_some()
            || v.paragraph.fields[10].is_some();
        (v.has_paragraph, v.has_text, layout)
    }

    /// Whether the resolved style can supply script, effect or alias values.
    #[doc(hidden)]
    #[must_use]
    pub fn has_extended_text(self) -> bool {
        self.effective().extended_text
    }

    /// Whether this style or an ancestor declares a tab collection.
    #[must_use]
    pub fn has_tab_stops(self) -> bool {
        self.effective().tabs.is_some()
    }

    /// Tab stops from the closest style that declares them.
    #[must_use]
    pub fn inherited_tab_stops(self) -> Option<Vec<crate::body::parts::TabStop<'a>>> {
        Self {
            body: self.body,
            index: self.effective().tabs?,
        }
        .tab_stops()
    }

    /// Local paragraph properties with missing values inherited from parents.
    #[must_use]
    pub fn inherited_paragraph_properties(self) -> ParagraphProperties<'a> {
        let value = &self.effective().paragraph;
        ParagraphProperties {
            fields: Cow::Borrowed(&value.fields),
            edges: Cow::Borrowed(&value.edges),
            conflicting_edges: value.conflicting_edges,
            keep_lines: value.keep_lines,
            widows: value.widows,
            orphans: value.orphans,
            after_last: value.after_last,
            master: value.master,
            restart: value.restart,
        }
    }
}
