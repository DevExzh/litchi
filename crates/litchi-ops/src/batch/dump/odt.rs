//! Publish formatted ODT paragraphs together before adding their inline children.
use super::{ElementKind, Out};
use litchi_core::FileFormat;

pub(super) fn group(out: &mut Out, first: usize) {
    if out.format == FileFormat::Odt
        && out.items.len() > crate::transaction::SemanticLimits::default().max_operations()
    {
        let count = out.items.len();
        out.items.retain(|item| !layout_only(item));
        if count != out.items.len() {
            out.warnings.push(super::Error::new(
                super::Code::UnsupportedProperty,
                "dump skipped cell paragraph layout to keep the batch within the operation limit",
            ));
        }
    }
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
    props: &mut super::Props<'_>,
    dropped: &mut Vec<&'static str>,
    warned: &mut u8,
) {
    let Some(p) = node.as_odt().and_then(|n| n.leaf()) else {
        return;
    };
    if p.is_numbered() {
        let kind = props
            .get(crate::Key::wire("listStyle"))
            .and_then(super::PropValue::as_text);
        let start = crate::Key::wire("start");
        let boundary = if kind == Some("ordered") && props.get(start.clone()).is_none() {
            p.list_boundary()
        } else {
            None
        };
        if boundary == Some(true) {
            props.push(start, 1i64);
        } else if *warned & 1 == 0 && (kind.is_none() || boundary == Some(false)) {
            *warned |= 1;
            dropped.push("listStyle");
        }
    }
    if *warned & 6 != 6
        && let Some(name) = p.style_name()
        && let Some(style) = p.formatting_style(&name)
        && style.has_paragraph_layout()
    {
        if *warned & 2 == 0
            && style.has_tab_stops()
            && props.get(crate::Key::wire("tabs")).is_none()
        {
            *warned |= 2;
            dropped.push("tabs");
        }
        if *warned & 4 == 0
            && let Some(key) =
                crate::format::odt::write::missing_border(style.resolved_properties().0, props)
        {
            *warned |= 4;
            dropped.push(key);
        }
    }
}

/// Native items retain their structural addresses in the source. Replay
/// builds their labeled paragraphs directly under the new body.
pub(super) fn list(
    out: &mut Out,
    node: &super::Node<'_>,
    doc: &super::Doc,
    paragraphs: &mut usize,
    depth: u8,
) -> super::Result<()> {
    for child in super::children(node) {
        let item = child?;
        for block in super::children(&item) {
            let block = block?;
            match block.kind() {
                ElementKind::Paragraph => {
                    *paragraphs += 1;
                    super::paragraph(
                        out,
                        &block,
                        "/body",
                        &format!("/body/p[{paragraphs}]"),
                        false,
                        doc,
                    )?;
                },
                ElementKind::List if depth < 8 => list(out, &block, doc, paragraphs, depth + 1)?,
                _ => out.skip(&block),
            }
        }
    }
    Ok(())
}

/// Keep the original paragraph and all rich runs when replay has no
/// space for an extra layout-only set on the cell's first paragraph.
fn layout_only(item: &super::BatchItem<'_>) -> bool {
    item.path
        .as_deref()
        .is_some_and(|p| p.ends_with("/p[1]") && p.contains("/tc["))
        && item.props.as_ref().is_some_and(|props| {
            props.iter().all(|(k, _)| {
                let key = k.as_str();
                matches!(
                    key,
                    "tabs" | "contextualSpacing" | "listStyle" | "numLevel" | "start"
                ) || key.starts_with("border.")
                    || key.starts_with("padding.")
            })
        })
}

/// A cell starts with a blank paragraph. A single plain run can share
/// the assignment which already formats that paragraph.
pub(super) fn cell(out: &mut Out, first: usize) {
    if let [set, run] = &mut out.items[first..]
        && layout_only(set)
        && run.kind.as_deref() == Some(ElementKind::Run.as_str())
        && let Some(props) = &run.props
        && props.len() == 1
        && let Some(text) = props.get(crate::Key::wire("text"))
    {
        set.props
            .get_or_insert_default()
            .push(crate::Key::wire("text"), text.clone());
        out.items.pop();
    }
}
