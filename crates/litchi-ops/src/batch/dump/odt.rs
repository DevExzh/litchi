//! Publish formatted ODT paragraphs together before adding their inline children.
mod history;
mod metadata;
pub(super) use metadata::document_properties;

use super::{BatchItem, ElementKind, Out};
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
    let mut children = Vec::new();
    for item in out.items.split_off(first) {
        if body_inline(&item) {
            children.push(item);
        } else {
            out.items.push(item);
        }
    }
    out.items.extend(children);
}

fn body_inline(item: &BatchItem<'_>) -> bool {
    item.parent
        .as_deref()
        .or(item.path.as_deref())
        .is_some_and(|path| path.starts_with("/body/p["))
}
