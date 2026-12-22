//! Keep ODT paragraph layout in one batch of adds so paragraphs share derived styles.
use super::{ElementKind, Out};
use litchi_core::FileFormat;

pub(super) fn group(out: &mut Out, first: usize) {
    let paragraph = ElementKind::Paragraph.as_str();
    if out.format != FileFormat::Odt
        || !out.items[first..].iter().any(|item| {
            item.kind.as_deref() == Some(paragraph)
                && item.parent.as_deref() == Some("/body")
                && item.props.as_ref().is_some_and(|props| {
                    props.iter().any(|(key, _)| {
                        let key = key.as_str();
                        matches!(key, "contextualSpacing" | "tabs")
                            || key.starts_with("border.")
                            || key.starts_with("padding.")
                    })
                })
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
