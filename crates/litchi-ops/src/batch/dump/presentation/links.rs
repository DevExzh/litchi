//! Frame attributes and click actions. A jump may name a later slide,
//! and grouping changes the addresses of its members.
use super::{ElementKind, Node, Omissions, Props, history};
use crate::format::pptx::{fits_attribute, parse_link};
use crate::{BatchItem, Key, PropValue};
use litchi_pptx::hyperlinks::Target;

pub(super) struct Link {
    source: usize,
    target: Option<usize>,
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
        let mut props = Props::new();
        if let Some(tip) = tooltip {
            props.push(Key::wire("tooltip"), tip);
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
            slides[owner - 1].links.push(item);
            count += 1;
        }
        count
    }
}
