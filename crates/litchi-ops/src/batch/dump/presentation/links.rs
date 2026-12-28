//! Frame attributes and click actions. A jump may name a later slide,
//! and grouping changes the addresses of its members.
use super::{ElementKind, Node, Omissions, Props};
use crate::format::pptx::{attribute_bytes, fits_property, parse_link};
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
            let end = self.path.find("/paragraph[").unwrap_or(self.path.len());
            self.path.insert_str(end, &format!("/shape[{slot}]"));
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
            if !fits_property(key, value) {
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
        if !self.extras {
            // Without its own item the click stays with its drawing.
            props.push(Key::wire("link"), value);
            if let Some(tip) = tooltip {
                props.push(Key::wire("tooltip"), tip);
            }
            return;
        }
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

    /// The items that set the links, and how many bytes these edits retain on
    /// each source slide for the clicks that they repeat on the runs of a box.
    pub(super) fn resolve_links(
        &mut self,
        numbers: &[usize],
    ) -> (Vec<BatchItem<'static>>, Vec<usize>) {
        let mut items = Vec::new();
        // The links of each slide, and the bytes of their clicks.
        let mut clicks = vec![(0usize, 0usize); numbers.len()];
        let slide = |index: usize| numbers.get(index).copied().filter(|&n| n != 0);
        for mut link in std::mem::take(&mut self.links) {
            if slide(link.source).is_none() {
                continue;
            }
            if let Some(target) = link.target {
                let Some(n) = slide(target) else {
                    self.record(ElementKind::Hyperlink, "unavailable link", &link.original);
                    continue;
                };
                link.props.push(Key::wire("link"), format!("slide[{n}]"));
            }
            let mut item = BatchItem::new("set");
            item.path = Some(link.path.into());
            item.props = Some(link.props);
            items.push(item);
            if let Some((count, bytes)) = clicks.get_mut(link.source) {
                *count += 1;
                *bytes = bytes.saturating_add(link.run_bytes);
            }
        }
        // Each of them can retain all clicks of its slide twice.
        let repeated = clicks
            .into_iter()
            .map(|(count, bytes)| bytes.saturating_mul(2 * count))
            .collect();
        (items, repeated)
    }
}
