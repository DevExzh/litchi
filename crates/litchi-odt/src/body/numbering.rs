//! Paragraph labels, including one-item lists linked by text:continue-list.
use super::{
    Body, Kind, Node, Parts, PartsView,
    parts::ListLevelKind,
    xml::{self, Ns},
};
use std::ops::Range;

/// The list label on a paragraph.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Numbering {
    /// Remove a numbered-paragraph wrapper.
    None,
    /// An unordered list, with a zero-based level.
    Bullet(u8),
    /// A decimal list at a zero-based level, optionally restarting at a value.
    Ordered(u8, Option<u16>),
}

#[derive(Debug)]
pub(super) struct Wrapper {
    pub node: u32,
    pub group: u32,
    pub start: u32,
    pub open_end: u32,
    pub close: u32,
    pub end: u32,
}

impl Body<'_> {
    pub(super) fn list_parts(&self) -> Option<PartsView<'_>> {
        Some(
            self.tree
                .lists
                .get_or_init(|| Parts::build(*self).ok().map(Box::new))
                .as_ref()?
                .view(*self),
        )
    }
}

impl<'a> Node<'a> {
    pub(super) fn wrapper(self) -> Option<&'a Wrapper> {
        let entries = &self.body.tree.numbered;
        let i = entries.binary_search_by_key(&self.id.0, |w| w.node).ok()?;
        let w = &entries[i];
        let data = self.body.data(self.id);
        (data.start >= w.open_end && data.end <= w.close).then_some(w)
    }

    pub(super) fn block_range(self) -> Range<usize> {
        self.wrapper()
            .map_or_else(|| self.range(), |w| w.start as usize..w.end as usize)
    }

    /// Whether a numbered paragraph or a structured list item owns this node.
    #[must_use]
    pub fn is_numbered(self) -> bool {
        self.wrapper().is_some() || self.parent().is_some_and(|n| n.kind() == Kind::ListItem)
    }

    /// The paragraph's bullet or decimal label and its level. List headers and
    /// additional paragraphs of the same item do not have a separate label.
    #[must_use]
    pub fn numbering(self) -> Option<Numbering> {
        let (name, level, start) = if let Some(w) = self.wrapper() {
            let tag = &self.body.content[w.start as usize..w.open_end as usize];
            let attr = |key| xml::attribute(tag, self.body.prefixes(), Ns::Text, key);
            if w.group != 0 {
                let head = &self.body.content[w.start as usize..self.range().start];
                let item = &head[head.rfind('<')?..];
                let level = head.matches(":list-item").count() as u16;
                (
                    attr("style-name")?,
                    level,
                    xml::attribute(item, self.body.prefixes(), Ns::Text, "start-value"),
                )
            } else {
                (
                    attr("style-name")?,
                    attr("level")
                        .as_deref()
                        .unwrap_or("1")
                        .parse::<u16>()
                        .ok()?,
                    attr("start-value"),
                )
            }
        } else {
            let item = self.parent()?;
            if item.kind() != Kind::ListItem
                || item.children().next()?.id() != self.id
                || !self.body.prefixes().is(
                    xml::tag_name(item.start_tag()).as_bytes(),
                    Ns::Text,
                    "list-item",
                )
            {
                return None;
            }
            let mut level = 0;
            let mut name = None;
            let mut at = item.parent();
            while let Some(p) = at.filter(|n| n.kind() == Kind::List) {
                level += 1;
                name = name.or_else(|| p.style_name());
                at = p
                    .parent()
                    .filter(|n| n.kind() == Kind::ListItem)
                    .and_then(Node::parent);
            }
            (name?, level, item.raw_attribute(Ns::Text, "start-value"))
        };
        let entry = self.body.list_parts()?.list_style(&name)?.level(level)?;
        let depth = u8::try_from(level.checked_sub(1)?)
            .ok()
            .filter(|v| *v <= 8)?;
        match entry.kind() {
            ListLevelKind::Bullet => Some(Numbering::Bullet(depth)),
            ListLevelKind::Number if entry.num_format().as_deref() == Some("1") => {
                let restart = match start {
                    Some(s) => Some(s.parse::<u16>().ok().filter(|v| *v <= 32767)?),
                    None => None,
                };
                Some(Numbering::Ordered(depth, restart))
            },
            _ => None,
        }
    }
}

pub(super) fn preceding(body: Body<'_>, target: Option<Node<'_>>) -> Option<u32> {
    let id = if let Some(target) = target {
        let rows = &body.tree.numbered;
        let i = rows.partition_point(|w| w.node < target.id.0);
        let id = super::NodeId(rows.get(i.checked_sub(1)?)?.node);
        if body.data(id).next_sibling != target.id.0 {
            return None;
        }
        id
    } else {
        super::NodeId(body.data(super::NodeId::BODY).last_child)
    };
    body.node(id)?.wrapper().map(|w| w.group)
}
