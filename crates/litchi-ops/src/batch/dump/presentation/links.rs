//! Frame attributes and click actions. A jump may name a later slide,
//! and grouping changes the addresses of its members.
use super::{ElementKind, Node, Omissions, Props, history};
use crate::format::pptx::{attribute_bytes, fits_attribute, parse_link};
use crate::{BatchItem, Key, PropValue};
use litchi_pptx::hyperlinks::Target;

pub(super) struct Link {
    source: usize,
    target: Option<usize>,
    run_bytes: usize,
    placeholder: Option<u32>,
    path: String,
    original: String,
    props: Props<'static>,
}

impl Link {
    pub(super) fn placeholders(&mut self, slots: &[(u32, usize, usize)]) {
        if let Some(id) = self.placeholder
            && let Some((_, slot, _)) = slots.iter().find(|entry| entry.0 == id)
        {
            self.path.push_str(&format!("/shape[{slot}]"));
        }
    }
}

impl Omissions {
    pub(super) fn frame(
        &mut self,
        node: &Node<'_>,
        props: &mut Props<'static>,
        text: &str,
        address: std::fmt::Arguments<'_>,
    ) {
        let Some(owner) = node.as_pptx() else { return };
        let mut link = None;
        let mut tooltip = None;
        let mut oversized = false;
        props.retain(&mut |key, value| {
            if matches!(key, "name" | "alt" | "tooltip" | "link")
                && value.as_text().is_some_and(|v| !fits_attribute(v))
            {
                oversized = true;
                return false;
            }
            let dest = match key {
                "link" => &mut link,
                "tooltip" => &mut tooltip,
                _ => return true,
            };
            *dest = Some(std::mem::replace(value, PropValue::Null));
            false
        });
        if oversized {
            self.note(node, "oversized XML attributes");
        }
        let Some(value) = link else { return };
        let Ok(Some(target)) = parse_link(value.as_text().unwrap_or_default(), usize::MAX) else {
            self.note(node, "link");
            return;
        };
        // The shape writer also stamps the click on each nonempty text
        // run. A URL lives in the relationships part, an action on every run.
        let runs = text
            .split(['\n', '\u{b}'])
            .filter(|s| !s.is_empty())
            .count();
        let action = match &target {
            Target::Action(action) => attribute_bytes(action),
            _ => 0,
        };
        let limit = litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes;
        let mut run_bytes = runs.saturating_mul(200 + action);
        if run_bytes > limit {
            self.note(node, "repeated link");
            return;
        }
        let mut props = Props::new();
        if let Some(tip) = tooltip {
            let repeated = runs.saturating_mul(tip.as_text().map_or(0, attribute_bytes));
            if repeated > limit - run_bytes {
                self.note(node, "repeated tooltip");
            } else {
                run_bytes += repeated;
                props.push(Key::wire("tooltip"), tip);
            }
        }
        let target = if let Target::Slide(pos) = target {
            Some(pos.get())
        } else {
            props.push(Key::wire("link"), value);
            None
        };
        let placeholder = if matches!(node.kind(), ElementKind::Title | ElementKind::Placeholder) {
            owner.shape().and_then(|s| s.view().id())
        } else {
            None
        };
        self.links.push(Link {
            source: owner.slide().unwrap_or_default(),
            target,
            run_bytes,
            placeholder,
            path: address.to_string(),
            original: node.positional_path().to_string(),
            props,
        });
    }

    pub(super) fn resolve_links(
        &mut self,
        numbers: &[usize],
        slides: &mut [history::Slide],
        enabled: bool,
    ) -> usize {
        let mut count = 0;
        let slide = |index: usize| numbers.get(index).copied().filter(|&n| n != 0);
        for mut link in std::mem::take(&mut self.links) {
            let Some(owner) = slide(link.source) else {
                continue;
            };
            if !enabled || link.target.is_some_and(|n| slide(n).is_none()) {
                self.record(ElementKind::Hyperlink, "unavailable link", &link.original);
                continue;
            }
            if let Some(n) = link.target.and_then(slide) {
                link.props.push(Key::wire("link"), format!("slide[{n}]"));
            }
            let mut item = BatchItem::new("set");
            item.path = Some(link.path.into());
            item.props = Some(link.props);
            slides[owner - 1].links.push((item, link.run_bytes));
            count += 1;
        }
        count
    }
}
