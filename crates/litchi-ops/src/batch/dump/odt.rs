//! Publish formatted ODT paragraphs together before adding their inline children.
use super::{ElementKind, Out};
use litchi_core::FileFormat;

pub(super) fn group(out: &mut Out, first: usize) {
    let paragraph = ElementKind::Paragraph.as_str();
    if out.format != FileFormat::Odt
        || !out.items[first..].iter().any(|item| {
            item.kind.as_deref() == Some(paragraph)
                && item.parent.as_deref() == Some("/body")
                && item.props.as_ref().is_some_and(|props| !props.is_empty())
        })
    {
        return;
    }

    // Body paragraphs have no text assignment here. Their inline children
    // address the finished paragraph sequence, independently of layout.
    let mut children = Vec::new();
    for item in out.items.split_off(first) {
        if item
            .parent
            .as_deref()
            .or(item.path.as_deref())
            .is_some_and(|path| path.starts_with("/body/p["))
        {
            children.push(item);
        } else {
            out.items.push(item);
        }
    }
    out.items.extend(children);
}

/// Check the cached locations only. The format iterator has already attempted
/// to represent these properties and must not have to parse them again.
pub(super) fn omitted(
    node: &super::Node<'_>,
    props: &super::Props<'_>,
    dropped: &mut Vec<&'static str>,
) {
    let Some(p) = node.as_odt().and_then(|n| n.leaf()) else {
        return;
    };
    if p.is_numbered() && props.get(crate::Key::wire("listStyle")).is_none() {
        dropped.push("listStyle");
    }
    if let Some(name) = p.style_name()
        && p.formatting_style(&name)
            .is_some_and(|style| style.has_tab_stops())
        && props.get(crate::Key::wire("tabs")).is_none()
    {
        dropped.push("tabs");
    }
}
