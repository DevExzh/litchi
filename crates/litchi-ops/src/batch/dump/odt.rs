//! Publish formatted ODT paragraphs together before adding their inline children.
pub(super) mod drawing;
mod history;
pub(super) mod marks;
mod metadata;
pub(super) use metadata::document_properties;

use super::{BatchItem, ElementKind, Node, Out, Props, Result};
use litchi_core::FileFormat;

pub(super) fn group(out: &mut Out, first: usize) {
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    if out.format == FileFormat::Odt && out.items.len() > limit {
        // Fold consecutive plain paragraph/run pairs only when needed.
        // Each paragraph keeps its ordinal so later paths stay valid.
        out.items.dedup_by(|run, paragraph| {
            if paragraph.parent.as_deref() == Some("/body")
                && paragraph.kind.as_deref() == Some("paragraph")
                && paragraph.props.is_none()
                && run.kind.as_deref() == Some("run")
                && run
                    .props
                    .as_ref()
                    .is_some_and(|p| p.len() == 1 && p.get(crate::Key::wire("text")).is_some())
            {
                paragraph.props = run.props.take();
                true
            } else {
                false
            }
        });
        out.odt_literal_pairs = 0;
    }
    if out.items.len() > limit {
        marks::remove(out);
    }
    if out.format == FileFormat::Odt && out.items.len() > limit {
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

    // References to an earlier picture must stay after its add, including
    // when the first use is in a table and the second in a body paragraph.
    if !out.frames.nested {
        group_inlines(out, first);
    }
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

/// Check the cached locations only. The format iterator has already attempted
/// to represent these properties and must not have to parse them again.
pub(super) fn omitted(
    node: &Node<'_>,
    props: &mut Props<'_>,
    dropped: &mut Vec<&'static str>,
    out: &mut Out,
) {
    let warned = &mut out.omitted_odt;
    let Some(p) = node.as_odt().and_then(|n| n.leaf()) else {
        return;
    };
    if props.get(crate::Key::wire("breakBefore")).is_some() {
        props.retain(&mut |key, _| key != "pageBreakBefore");
    }
    let previous = out.list_counts.1.take();
    if p.is_numbered() {
        let id = props
            .get(crate::Key::wire("numId"))
            .and_then(super::PropValue::as_text)
            .and_then(|s| s.parse::<u32>().ok());
        let explicit = id.is_some();
        if explicit {
            *warned |= 8;
        }
        let kind = props
            .get(crate::Key::wire("listStyle"))
            .and_then(super::PropValue::as_text)
            .map(|name| name == "ordered");
        let start = crate::Key::wire("start");
        if let Some(id) = id
            && kind == Some(true)
        {
            let depth = props
                .get(crate::Key::wire("numLevel"))
                .and_then(super::PropValue::as_text)
                .and_then(|n| n.parse().ok())
                .unwrap_or(0);
            let held = match props.get(start.clone()) {
                Some(super::PropValue::Int(n)) => Some(*n as u32),
                _ => None,
            };
            out.list_counts.1 = Some(id);
            match p.replay_start(
                &mut out.list_counts.0,
                id,
                depth,
                held,
                previous == Some(id),
            ) {
                Ok(Some(n)) => props.push(start.clone(), i64::from(n)),
                Err(_) if *warned & 16 == 0 => {
                    *warned |= 16;
                    out.warnings.push(
                        super::Error::new(
                            super::Code::UnsupportedProperty,
                            "dump could not preserve an interrupted ODT list continuation",
                        )
                        .with_property_wire("start"),
                    );
                },
                _ => {},
            }
        }
        // A new explicit list restarts at the level's own start value.
        let boundary = if !explicit && kind == Some(true) && props.get(start.clone()).is_none() {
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
    if *warned & 32 == 0
        && let Some(style) = p.style_name().and_then(|name| p.formatting_style(&name))
        && style.resolved_properties().0.has_page_transition()
    {
        *warned |= 32;
        dropped.push("page-number");
    }
    if *warned & 6 != 6
        && let Some(name) = p.style_name()
        && let Some(style) = p.formatting_style(&name)
        && style.formatting_groups().2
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
    node: &Node<'_>,
    doc: &super::Doc,
    paragraphs: &mut usize,
    depth: u8,
) -> Result<()> {
    let before = *paragraphs;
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
    if depth == 0 && *paragraphs != before {
        let expanded = out.marks.lists.last().map_or(0, |pair| pair.1);
        out.marks
            .lists
            .push((before - expanded, expanded + *paragraphs - before));
    }
    Ok(())
}

/// Keep the original paragraph and all rich runs when replay has no
/// space for an extra layout-only set on the cell's first paragraph.
fn layout_only(item: &BatchItem<'_>) -> bool {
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

/// A single plain run can share the paragraph add or the assignment
/// which already formats a cell's first paragraph.
pub(super) fn pack_text(out: &mut Out, first: usize, existing: bool) {
    if let [set, run] = &mut out.items[first..]
        && (!existing || layout_only(set))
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

fn body_inline(item: &BatchItem<'_>) -> bool {
    // Comments are emitted after all runs, including those in tables.
    item.kind.as_deref() == Some("comment")
        || item
            .parent
            .as_deref()
            .or(item.path.as_deref())
            .is_some_and(|path| path.starts_with("/body/p["))
}

/// One literal space between words needs no expansion. Encoded references,
/// line breaks, tabs and collapsible space runs need the full ODF codec.
fn literal(text: &str, may_have_spaces: bool) -> bool {
    let bytes = text.as_bytes();
    !text.starts_with(' ')
        && memchr::memchr3(b'\t', b'\n', 11, bytes).is_none()
        && memchr::memchr3(b'&', b'<', b'>', bytes).is_none()
        && memchr::memchr3(b'"', b'\'', b'\r', bytes).is_none()
        && (!may_have_spaces || memchr::memmem::find(bytes, b"  ").is_none())
}

/// A literal list item without a paragraph style has only its label
/// and text to emit. Avoid materializing and then folding a separate run.
#[inline(never)]
pub(super) fn plain_item(out: &mut Out, node: &Node<'_>) -> bool {
    use litchi_odt::body::{Kind, Numbering};
    let Some(p) = node.as_odt().and_then(|n| n.leaf()) else {
        return false;
    };
    if !p.is_numbered() || p.style_name().is_some() {
        return false;
    }
    let Some(c) = p.children().next().filter(|c| {
        c.kind() == Kind::Text
            && c.range() == p.content_range()
            && c.next_sibling().is_none()
            && c.xml().len() <= marks::MAX_TEXT
            && literal(c.xml(), true)
    }) else {
        return false;
    };
    let Some((label, id, _)) = p.list_binding() else {
        return false;
    };
    let (kind, depth, start) = match label {
        Numbering::Bullet(n) => ("bullet", n, None),
        Numbering::Ordered(n, start) => ("ordered", n, start),
        Numbering::None => return false,
    };
    let mut props = Props::with_capacity(
        2 + usize::from(id.is_some())
            + usize::from(depth != 0)
            + usize::from(start.is_some() || id.is_none()),
    );
    let key = crate::Key::wire;
    props.push(key("listStyle"), kind);
    if depth != 0 {
        props.push(key("numLevel"), depth.to_string())
    }
    if let Some(v) = start {
        props.push(key("start"), i64::from(v))
    }
    if let Some(id) = id {
        props.push(key("numId"), id.to_string())
    }
    let mut dropped = Vec::new();
    omitted(node, &mut props, &mut dropped, out);
    if !dropped.is_empty() {
        metadata::warn(
            out,
            "dump cannot preserve the original list numbering. Replay may restart or omit the list.",
            Some("listStyle"),
        );
    }
    props.push(key("text"), c.xml().to_owned());
    out.add("/body", ElementKind::Paragraph, props);
    true
}

/// A bare character run covering the paragraph has no attributes or
/// style of its own. Emit it once without reconstructing a second copy
/// for comparison before budgeting the final document edit.
pub(super) fn single_text_run(out: &mut Out, paragraph: &Node<'_>, path: &str) -> Result<bool> {
    let Some(leaf) = paragraph.as_odt().and_then(|node| node.leaf()) else {
        return Ok(false);
    };
    let Some(child) = leaf.children().next().filter(|child| {
        child.kind() == litchi_odt::body::Kind::Text
            && child.range() == leaf.content_range()
            && child.next_sibling().is_none()
    }) else {
        return Ok(false);
    };
    let mut props = Props::new();
    let raw = child.xml();
    if raw.len() > marks::MAX_TEXT {
        // Use the ordinary inline path, which can split a long value.
        return Ok(false);
    }
    let spaces = memchr::memchr(b' ', raw.as_bytes()).is_some();
    if literal(raw, spaces) {
        // The metadata history check can reuse this proof for documents
        // made entirely of unformatted paragraph and literal run pairs.
        if !spaces
            && out.items.len() == 2 * out.odt_literal_pairs + 2
            && out.items.last().is_some_and(|item| {
                item.kind.as_deref() == Some("paragraph")
                    && item.props.is_none()
                    && item.parent.as_deref() == Some("/body")
            })
        {
            out.odt_literal_pairs += 1;
        }
        props.push(crate::Key::wire("text"), raw.to_owned());
    } else {
        let text = super::text(paragraph)?;
        if !text.is_empty() {
            props.push(crate::Key::wire("text"), super::break_lines(&text));
        }
    }
    out.add(path, ElementKind::Run, props);
    Ok(true)
}

/// Leave room for XML events as well as the run byte limit. In particular,
/// each escaped ampersand becomes a separate event in the authored fragment.
pub(super) const RUN_CHUNK: usize = marks::MAX_TEXT / 2;

#[inline(never)]
pub(super) fn split_run(
    out: &mut Out,
    path: &str,
    mut text: &str,
    add: &Props<'static>,
    rest: &Props<'static>,
    runs: &mut usize,
    run_end: usize,
) {
    while !text.is_empty() {
        let (part, tail) = text.split_at(text.floor_char_boundary(RUN_CHUNK));
        let props = add
            .clone()
            .with(crate::Key::wire("text"), super::break_lines(part));
        out.add(path, ElementKind::Run, props);
        *runs += 1;
        if !rest.is_empty() {
            out.set(&format!("{path}/r[{runs}]"), rest.clone());
        }
        if !tail.is_empty() {
            out.marks.extra_runs.push(run_end);
        }
        text = tail;
    }
}

/// A missing or unrepresentable target cannot be replayed as an ODT
/// hyperlink. Retain its label in place and report the loss once.
pub(super) fn plain_link(
    out: &mut Out,
    link: &Node<'_>,
    path: &str,
    add: &Props<'_>,
    text: &str,
) -> bool {
    if link.as_odt().and_then(|node| node.leaf()).is_some_and(|n| {
        n.children()
            .any(|c| c.kind() == litchi_odt::body::Kind::Frame)
    }) {
        drawing::warn(out);
    }
    if text.len() > marks::MAX_TEXT {
        out.skip(link);
        return true;
    }
    if add
        .get(crate::keys::URL)
        .and_then(crate::PropValue::as_text)
        .is_some_and(|url| litchi_odt::body::check_href(url).is_ok())
    {
        return false;
    }
    if !out.omitted_odt_urls {
        out.omitted_odt_urls = true;
        out.warnings.push(
            crate::Error::new(
                crate::Code::UnsupportedProperty,
                "dump kept link text without a usable ODT hyperlink target",
            )
            .with_property_wire("url")
            .with_format(FileFormat::Odt),
        );
    }
    if let Some(leaf) = link.as_odt().and_then(|node| node.leaf()) {
        out.marks.extra_runs.push(leaf.range().end);
    }
    out.add(
        path,
        ElementKind::Run,
        Props::new().with(crate::Key::wire("text"), super::break_lines(text)),
    );
    true
}

// The declaration is first, then a single publication of list styles.
pub(super) fn definitions(out: &mut Out, root: &Node<'_>, blank: &crate::File) -> Result<()> {
    let Some(odt) = root.as_odt() else {
        return Ok(());
    };
    let limits = crate::transaction::SemanticLimits::default();
    let left = limits.max_operations().saturating_sub(out.items.len() + 2);
    let Some(file) = blank.odt_family() else {
        return Ok(());
    };
    let mut originals = Vec::new();
    let (items, mut skipped) = odt.list_seeds(file.body()?, left, &mut originals)?;
    let count = items.len();
    if count != 0 {
        out.items.reserve_exact(count);
        for props in items {
            out.add("/numbering", ElementKind::AbstractNum, props);
        }
        out.items[1..].rotate_right(count);
        if !history::fits(out, blank, 0, limits.max_snapshot_bytes())? {
            out.items.drain(1..=count);
            originals.clear();
            skipped = true;
        }
    }
    // Replay starts with the built-in style. Omitted definitions must never
    // leave dangling references in paragraph assignments.
    if out.omitted_odt & 8 != 0 {
        for item in &mut out.items {
            if let Some(props) = &mut item.props {
                props.retain(&mut |key, value| {
                    if key != "numId" {
                        return true;
                    }
                    let Some(index) = value
                        .as_text()
                        .and_then(|id| id.parse::<u32>().ok())
                        .and_then(|id| originals.binary_search(&id).ok())
                    else {
                        skipped = true;
                        return false;
                    };
                    *value = (index + 1).to_string().into();
                    true
                });
            }
        }
    }
    if skipped {
        metadata::warn(
            out,
            "dump skipped ODT list styles or names due to master-page scope, unsupported formats or replay limits",
            Some("numbering"),
        );
    }
    Ok(())
}
