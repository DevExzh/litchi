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
                .get_or_init(|| {
                    // The body index already recorded the start of office:text.
                    // Only the style declarations before it can define labels.
                    let mut styles = *self;
                    styles.content = &self.content[..self.data(super::NodeId::BODY).start as usize];
                    Parts::build(styles).ok().map(Box::new)
                })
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
                let level = (memchr::memchr_iter(b'<', head.as_bytes()).count() / 2) as u16;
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
                    None => {
                        // A native level can declare its own initial value.
                        // Only its first item starts at that value.
                        let first = self
                            .parent()
                            .filter(|p| p.kind() == Kind::ListItem)
                            .and_then(|item| {
                                item.parent().filter(|list| {
                                    list.children().next().is_some_and(|c| c.id() == item.id())
                                })
                            });
                        match first {
                            Some(list) if !list.continues() => match entry.start_value() {
                                None | Some(1) => None,
                                Some(n) if n <= 32767 => Some(n as u16),
                                _ => return None,
                            },
                            _ => None,
                        }
                    },
                };
                Some(Numbering::Ordered(depth, restart))
            },
            _ => None,
        }
    }
    // Node ids follow document order. Only the ancestors of the preceding
    // node need inspection, even for a paragraph at the end of a long list.
    pub(super) fn previous_block(self) -> Option<Self> {
        let parent = self.parent()?;
        let mut n = self.body.node(super::NodeId(self.id.0.checked_sub(1)?))?;
        while n.id() != parent.id() {
            if self.body.data(n.id()).next_sibling == self.id.0 {
                return Some(n);
            }
            n = n.parent()?;
        }
        None
    }

    fn continues(self) -> bool {
        self.raw_attribute(Ns::Text, "continue-list").is_some()
            || matches!(
                self.raw_attribute(Ns::Text, "continue-numbering")
                    .as_deref(),
                Some("true" | "1")
            )
    }

    /// An independent list following another numbered paragraph needs
    /// a restart on replay. An interrupted list cannot express its link
    /// to an earlier paragraph in the flat batch vocabulary.
    #[doc(hidden)]
    #[must_use]
    pub fn list_boundary(self) -> Option<bool> {
        if let Some(w) = self.wrapper() {
            if w.group == 0 {
                return None;
            }
            let prior = self.previous_block().and_then(Node::wrapper);
            if prior.is_some_and(|prev| prev.group == w.group) {
                return None;
            }
            let begins = self.body.content[..w.start as usize]
                .ends_with(&format!("xml:id=\"litchiList{}\"/>", w.group));
            return if begins {
                prior.map(|_| true)
            } else {
                Some(false)
            };
        }
        let item = self.parent()?;
        let root = item.parent()?;
        if item.kind() != Kind::ListItem
            || root.kind() != Kind::List
            || root.children().next()?.id() != item.id()
        {
            return None;
        }
        let prev = root.previous_block()?;
        if root.continues() {
            return (prev.kind() != Kind::List).then_some(false);
        }
        (prev.kind() == Kind::List || prev.wrapper().is_some()).then_some(true)
    }
}
