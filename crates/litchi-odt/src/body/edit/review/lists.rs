//! Writer wraps the deleted list items in a copy of their list. Only the
//! content between the first and last paragraph boundaries belongs here.
use super::{Kind, Node, Ns, Result, direct_children, end_tag, open_form, split, unsupported, xml};
use std::ops::Range;

pub(super) fn restore(parent: Node<'_>, list: &str) -> Result<String> {
    let p = parent.body().prefixes();
    let live = parent
        .parent()
        .filter(|n| n.kind() == Kind::ListItem)
        .and_then(Node::parent)
        .filter(|n| n.kind() == Kind::List)
        .ok_or_else(unsupported)?;
    let (tag, inner) = split(list);
    if live.style_name() != xml::attribute(tag, p, Ns::Text, "style-name") {
        return Err(unsupported());
    }
    let items = direct_children(inner)?;
    let edge = |(name, range): &(String, Range<usize>)| -> Result<Range<usize>> {
        let (tag, content) = split(&inner[range.clone()]);
        let children = direct_children(content)?;
        let [(paragraph, r)] = children.as_slice() else {
            return Err(unsupported());
        };
        if !p.is(name.as_bytes(), Ns::Text, "list-item")
            || paragraph != xml::tag_name(parent.start_tag())
        {
            return Err(unsupported());
        }
        let at = range.start + tag.len();
        Ok(at + r.start..at + r.end)
    };
    let first = edge(items.first().ok_or_else(unsupported)?)?;
    let last = edge(items.last().ok_or_else(unsupported)?)?;
    let (open, text) = split(&inner[first.clone()]);
    let mut result = text.to_owned();
    if first != last {
        result.push_str(&end_tag(open));
        result.push_str(&inner[first.end..last.start]);
        let (open, text) = split(&inner[last]);
        result.push_str(&open_form(open));
        result.push_str(text);
    }
    super::spaces::protect_leading(p, &mut result);
    Ok(result)
}

pub(super) fn siblings(first: Node<'_>, last: Node<'_>) -> bool {
    let (Some(a), Some(b)) = (first.parent(), last.parent()) else {
        return false;
    };
    a.kind() == Kind::ListItem
        && b.kind() == Kind::ListItem
        && a.parent().is_some_and(|list| {
            list.kind() == Kind::List && b.parent().is_some_and(|other| other.id() == list.id())
        })
        && first.next_sibling().is_none()
        && b.children().next().is_some_and(|n| n.id() == last.id())
}
