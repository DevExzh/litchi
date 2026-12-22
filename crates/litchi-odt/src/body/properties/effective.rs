//! Cache the result for every style visited, including intermediate parents.

use super::{ParagraphProperties, TextProperties};
use crate::body::Style;
use std::borrow::Cow;

#[derive(Clone, Debug, Default)]
pub(in crate::body) struct Resolved {
    text: TextProperties<'static>,
    paragraph: ParagraphProperties<'static>,
    tabs: Option<u32>,
}

impl Resolved {
    fn apply(&mut self, style: Style<'_>) {
        let data = style.data();
        if let Some((tag, p)) = style.property_tag(data.text.as_ref()) {
            self.text.overlay(tag, p);
        }
        if let Some((tag, p)) = style.property_tag(data.paragraph.as_ref()) {
            self.paragraph.overlay(tag, p);
            if style.tab_range().is_ok_and(|r| r.is_some()) {
                self.tabs = Some(style.index);
            }
        }
    }
}

impl<'a> Style<'a> {
    fn effective(self) -> &'a Resolved {
        let slot = &self.data().effective;
        if let Some(value) = slot.get() {
            return value;
        }
        self.resolve_chain()
    }

    #[inline(never)]
    fn resolve_chain(self) -> &'a Resolved {
        let mut path = Vec::new();
        let mut at = self;
        let mut base = Resolved::default();
        let mut seen = std::collections::HashSet::new();
        loop {
            if let Some(cached) = at.data().effective.get() {
                base = (**cached).clone();
                break;
            }
            if !path.is_empty() && !seen.insert(at.index) {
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
            let Some(parent) = at.parent_style() else {
                path.push(at);
                break;
            };
            if path.is_empty() {
                seen.insert(at.index);
            }
            path.push(at);
            at = parent;
        }
        for style in path.into_iter().rev() {
            base.apply(style);
            let _ = style.data().effective.set(Box::new(base.clone()));
        }
        self.data()
            .effective
            .get()
            .expect("the starting style is cached")
    }

    /// Local character properties with missing values inherited from parents.
    #[must_use]
    pub fn inherited_text_properties(self) -> TextProperties<'a> {
        TextProperties {
            fields: Cow::Borrowed(&self.effective().text.fields),
        }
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
            keep_lines: value.keep_lines,
            widows: value.widows,
            orphans: value.orphans,
        }
    }
}
