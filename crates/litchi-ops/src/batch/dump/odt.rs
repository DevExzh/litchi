//! Publish formatted ODT paragraphs together before adding their inline children.
mod history;
mod metadata;
pub(super) use metadata::document_properties;

use super::{BatchItem, ElementKind, Node, Out};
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

    group_inlines(out, first);
}

fn group_inlines(out: &mut Out, first: usize) {
    // Body paragraphs have no text assignment here. Their inline children
    // address the finished paragraph sequence, independently of layout.
    // Extract only the children. The other items stay in the dump's
    // allocation, which still has room to append the children again.
    let children: Vec<_> = out
        .items
        .extract_if(first.., |item| body_inline(item))
        .collect();
    out.items.extend(children);
}

fn body_inline(item: &BatchItem<'_>) -> bool {
    item.parent
        .as_deref()
        .or(item.path.as_deref())
        .is_some_and(|path| path.starts_with("/body/p["))
}

/// A bare run spanning the paragraph is already the full text. The leaf
/// decodes exactly the same source range for both, including references.
pub(super) fn single_text_run(paragraph: &Node<'_>) -> bool {
    let Some(leaf) = paragraph.as_odt().and_then(|node| node.leaf()) else {
        return false;
    };
    leaf.children().next().is_some_and(|child| {
        child.kind() == litchi_odt::body::Kind::Text
            && child.range() == leaf.content_range()
            && child.next_sibling().is_none()
    })
}
