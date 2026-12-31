//! Paragraph labels, including one-item lists linked by text:continue-list.
use super::{
    Body, Kind, Node, Parts, PartsView,
    parts::ListLevelKind,
    xml::{self, Ns},
};
use std::ops::Range;

pub(super) const LIST_PREFIX: &str = "litchi_Number";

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
    pub bullet: bool,
    pub start: u32,
    pub open_end: u32,
    pub close: u32,
    pub end: u32,
}

#[inline(never)]
pub(super) fn group_id(id: &str) -> Option<u32> {
    id.strip_prefix("litchiList")?.parse().ok()
}

impl Wrapper {
    pub(super) fn tag<'a>(&self, body: Body<'a>) -> &'a str {
        &body.content[self.start as usize..self.open_end as usize]
    }

    /// Whether this item carries the identity that later items continue.
    pub(super) fn is_first(&self, body: Body<'_>) -> bool {
        self.group != 0 && self.tag(body).contains("xml:id")
    }

    pub(super) fn nested(&self, node: Node<'_>) -> bool {
        node.body.content[self.open_end as usize..node.range().start].contains(":list>")
    }
}

fn explicit_name(name: &str) -> bool {
    name.starts_with(LIST_PREFIX) && name.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'_')
}

impl Body<'_> {
    /// Resolve a style created for an explicit list reference.
    #[doc(hidden)]
    #[must_use]
    pub fn explicit_list(&self, index: u32, depth: u8) -> Option<(String, bool)> {
        let style = self.list_parts()?.list_styles().nth(index as usize)?;
        let name = style.name()?;
        if !explicit_name(&name) && !style.edited_default(&name) {
            return None;
        }
        let kind = style.level(u16::from(depth) + 1)?.kind();
        (kind != ListLevelKind::Image).then(|| (name.into_owned(), kind == ListLevelKind::Bullet))
    }

    /// The list declarations in the style headers, without scanning body content.
    #[doc(hidden)]
    #[must_use]
    pub fn list_definitions(&self) -> Option<PartsView<'_>> {
        let header = &self.content[..self.data(super::NodeId::BODY).start as usize];
        if ![header, self.styles]
            .iter()
            .any(|s| memchr::memmem::find(s.as_bytes(), b":list-style").is_some())
        {
            return None;
        }
        self.list_parts()
    }

    #[inline(never)]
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
    #[inline(never)]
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

    /// Writer defaults the first paragraph of an unstyled list item
    /// to a bullet. A list header or a continuation has no marker.
    #[doc(hidden)]
    pub fn implicit_bullet(self) -> bool {
        let Some(item) = self.parent().filter(|n| n.kind() == Kind::ListItem) else {
            return false;
        };
        item.children().next().is_some_and(|n| n.id() == self.id())
            && self.body.prefixes().is(
                xml::tag_name(item.start_tag()).as_bytes(),
                Ns::Text,
                "list-item",
            )
            && item.parent().is_some_and(|list| {
                list.style_name().is_none()
                    && list.parent().is_some_and(|p| {
                        matches!(
                            p.kind(),
                            Kind::Section | Kind::Cell | Kind::Footnote | Kind::Endnote
                        )
                    })
            })
    }

    /// The paragraph's bullet or decimal label and its level. List headers and
    /// additional paragraphs of the same item do not have a separate label.
    #[must_use]
    pub fn numbering(self) -> Option<Numbering> {
        self.list_binding().map(|(n, _, _)| n)
    }

    /// Whether this paragraph owns a linked list item.
    #[doc(hidden)]
    #[must_use]
    pub fn has_list_wrapper(self) -> bool {
        self.wrapper().is_some_and(|w| w.group != 0)
    }

    /// The paragraph label, explicit list style index and number token.
    #[doc(hidden)]
    #[must_use]
    pub fn list_binding(self) -> Option<(Numbering, Option<u32>, char)> {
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
        let style = self.body.list_parts()?.list_style(&name)?;
        let id =
            (explicit_name(&name) || style.edited_default(&name)).then_some(style.index() as u32);
        let entry = style.level(level)?;
        let depth = u8::try_from(level.checked_sub(1)?)
            .ok()
            .filter(|v| *v <= 8)?;
        match entry.kind() {
            ListLevelKind::Bullet => Some((Numbering::Bullet(depth), id, '•')),
            ListLevelKind::Number => {
                let token = entry.num_format()?;
                if token != "1" && id.is_none() {
                    return None;
                }
                let fmt = token.chars().next().unwrap_or_default();
                let restart = match start {
                    Some(s) => Some(s.parse::<u16>().ok().filter(|v| *v <= 32767)?),
                    None => {
                        // A native level can declare its own initial value.
                        // Only its first item starts at that value.
                        let seeded = if let Some(w) = self.wrapper() {
                            w.group == 0 && self.first_in_group(w)
                        } else {
                            self.parent().is_some_and(|item| {
                                item.parent().is_some_and(|list| {
                                    list.children().next().is_some_and(|c| c.id() == item.id())
                                        && !list.continues()
                                })
                            })
                        };
                        match seeded {
                            true => match entry.start_value() {
                                None | Some(1) => None,
                                Some(n) if n <= 32767 => Some(n as u16),
                                _ => return None,
                            },
                            false => None,
                        }
                    },
                };
                Some((Numbering::Ordered(depth, restart), id, fmt))
            },
            _ => None,
        }
    }
    // Node ids follow document order. Only the ancestors of the preceding
    // node need inspection, even for a paragraph at the end of a long list.
    #[inline(never)]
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

    #[inline(never)]
    fn continues(self) -> bool {
        self.raw_attribute(Ns::Text, "continue-list").is_some()
            || matches!(
                self.raw_attribute(Ns::Text, "continue-numbering")
                    .as_deref(),
                Some("true" | "1")
            )
    }

    #[inline(never)]
    pub(super) fn group_name(self, w: &Wrapper) -> Option<std::borrow::Cow<'a, str>> {
        let (ns, key) = match w.group {
            0 => (Ns::Text, "list-id"),
            _ if w.is_first(self.body) => (Ns::Xml, "id"),
            _ => (Ns::Text, "continue-list"),
        };
        xml::attribute(w.tag(self.body), self.body.prefixes(), ns, key)
    }

    #[inline(never)]
    fn first_in_group(self, w: &Wrapper) -> bool {
        self.group_name(w)
            .is_some_and(|name| super::lookup(&self.body.tree.list_ids, &name) == Some(self.id.0))
    }

    /// Restore counters when replay joins independent lists or breaks
    /// a linked sequence. Nested interruptions may need parent counters.
    ///
    /// # Errors
    /// Returns an error when a single restart cannot represent the link.
    #[doc(hidden)]
    #[inline(never)]
    pub fn replay_start(
        self,
        next: &mut Vec<u32>,
        id: u32,
        depth: u8,
        start: Option<u32>,
        adjacent: bool,
    ) -> litchi_core::Result<Option<u32>> {
        let unknown = || litchi_core::Error::Unsupported("cannot restore list continuation".into());
        let Some(w) = self.wrapper().filter(|w| w.group != 0) else {
            // Native list bindings already include non-default starts.
            return match (start, self.list_boundary()) {
                (None, Some(false)) => Err(unknown()),
                (None, Some(true)) if adjacent && depth == 0 => Ok(Some(1)),
                (None, Some(true)) if adjacent => Err(unknown()),
                _ => Ok(None),
            };
        };
        let first = w.is_first(self.body);
        if first && start.is_none() && !adjacent {
            return Ok(None);
        }
        let restart = if first {
            adjacent && start.is_none()
        } else {
            !adjacent
                || self
                    .previous_block()
                    .and_then(Node::wrapper)
                    .is_none_or(|prev| prev.group != w.group)
        };
        if depth != 0 {
            return if restart { Err(unknown()) } else { Ok(None) };
        }
        // Reuse the document's sorted list index. Native group numbers
        // need not be dense, and an untrusted id must not size an allocation.
        let ids = &self.body.tree.list_ids;
        let name = self.group_name(w).ok_or_else(unknown)?;
        let slot = ids.len() - super::named(ids, &name).len();
        if next.is_empty() {
            next.resize(ids.len(), 0);
        }
        let counter = next.get_mut(slot).ok_or_else(unknown)?;
        let current = start
            .or((*counter != 0).then_some(*counter))
            .unwrap_or_else(|| {
                self.body
                    .list_parts()
                    .and_then(|view| view.list_styles().nth(id as usize))
                    .and_then(|style| style.level(1))
                    .and_then(|level| level.start_value())
                    .unwrap_or(1)
                    .saturating_add(u32::from(!first))
            });
        *counter = current.saturating_add(1);
        if !restart || start.is_some() {
            return Ok(None);
        }
        if current > 32767 {
            return Err(unknown());
        }
        Ok(Some(current))
    }

    /// An independent list after another numbered paragraph requires a
    /// restart. A link across an interruption cannot survive a flat replay.
    #[doc(hidden)]
    #[must_use]
    pub fn list_boundary(self) -> Option<bool> {
        if let Some(w) = self.wrapper() {
            let mut at = self.previous_block();
            while let Some(prev) = at.and_then(Node::wrapper) {
                if !prev.bullet || !prev.nested(at?) {
                    break;
                }
                at = at?.previous_block();
            }
            let prior = at.and_then(Node::wrapper).filter(|w| !w.bullet);
            if prior.is_some_and(|prev| {
                if w.group != 0 {
                    prev.group == w.group
                } else {
                    prev.group == 0 && self.group_name(w) == self.group_name(prev)
                }
            }) {
                return None;
            }
            return if self.first_in_group(w) {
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
        let before = root.previous_block();
        if let Some(id) = root.raw_attribute(Ns::Text, "continue-list") {
            // Only the immediately replayable list can supply the counter.
            // It can name the target itself or already continue that target.
            let target = super::lookup(&root.body.tree.native_ids, &id);
            return (!before.is_some_and(|n| {
                n.kind() == Kind::List
                    && target.is_some_and(|target| {
                        target as usize == n.range().start
                            || ((target as usize) < n.range().start
                                && n.raw_attribute(Ns::Text, "continue-list").as_deref()
                                    == Some(&id))
                    })
                    && n.style_name() == root.style_name()
            }))
            .then_some(false);
        }
        let prev = before?;
        if root.continues() {
            return (prev.kind() != Kind::List).then_some(false);
        }
        (prev.kind() == Kind::List || prev.wrapper().is_some()).then_some(true)
    }
}
