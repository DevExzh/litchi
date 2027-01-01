//! Publish formatted ODT paragraphs together before adding their inline children.
pub(super) mod blocks;
pub(super) mod drawing;
mod history;
pub(super) mod marks;
mod metadata;
pub(super) mod toc;
pub(super) mod values;
pub(super) use metadata::document_properties;

use super::{BatchItem, ElementKind, Node, Out, Props, Result};
use litchi_core::FileFormat;

/// A compact covered cell still occupies its full width before the next text.
pub(super) fn extra_columns(cell: &Node<'_>) -> usize {
    cell.as_odt()
        .and_then(|n| n.leaf())
        .and_then(|n| n.attribute(litchi_odt::body::Attribute::ColumnsRepeated))
        .and_then(|n| n.parse::<usize>().ok())
        .unwrap_or(1)
        .saturating_sub(1)
}

fn group(out: &mut Out, first: usize) {
    values::pack(out);
    if out.items.len() > crate::transaction::SemanticLimits::default().max_operations() {
        marks::remove(out);
    }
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
    // Cached index entries often alternate a bare paragraph with a link.
    // Publish the paragraphs together even when none have direct formatting.
    if out.format != FileFormat::Odt
        || !out.marks.packs()
            && !out.items[first..].iter().any(|item| {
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
        // Start the outline's packed paragraphs with their initial text,
        // even when the first paragraph gets all of its text from later
        // inline adds. Best effort can then group them from the start.
        if out.marks.packs()
            && let Some(item) = out.items[first..].iter_mut().find(|item| {
                item.kind.as_deref() == Some(paragraph)
                    && item.parent.as_deref() == Some("/body")
                    && crate::format::odt::write::coalesce::replay_group(item).is_some()
            })
            && item
                .props
                .as_ref()
                .is_none_or(|props| props.get(crate::keys::TEXT).is_none())
        {
            item.props
                .get_or_insert_default()
                .push(crate::Key::wire("text"), "");
        }
        group_inlines(out, first);
    }
}

/// Group the commands of a complete body. Take it back when it has too many
/// for one batch with native lists, or when it takes more room than the whole
/// dump that keeps text with its paragraphs and nothing in it can give way.
/// Returns whether the next body writes its lists. `start` holds the numbers
/// of commands and warnings before the body.
pub(super) fn complete(
    out: &mut Out,
    start: (usize, usize),
    lists: bool,
    native: bool,
) -> Option<bool> {
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    group(out, start.0);
    let mut cache = out.marks.cache;
    let crowded = out.items.len() > limit;
    let lists = if let toc::Cache::Main { rival } = cache
        && rival != usize::MAX
        && !drawing::gives_way(out)
        && (crowded || charges(&out.items).iter().all(|charge| *charge >= rival))
    {
        cache = toc::Cache::Only { last: true };
        true
    } else if lists
        && native
        && crowded
        && !out.marks.contents.as_ref().is_some_and(|p| p.can_omit())
    {
        false
    } else {
        return None;
    };
    out.items.truncate(start.0);
    out.warnings.truncate(start.1);
    out.omitted_odt = 0;
    out.omitted_odt_urls = false;
    out.frames = Default::default();
    out.list_counts = Default::default();
    out.marks = Default::default();
    out.values = Default::default();
    out.marks.cache = cache;
    Some(lists)
}

/// What the commands take in place, and with the text after all blocks.
fn charges(items: &[BatchItem<'static>]) -> [usize; 2] {
    [toc::room::charge(items), grouped_charge(items, &[])]
}

fn grouped_charge(items: &[BatchItem<'static>], tail: &[BatchItem<'static>]) -> usize {
    let blocks = items.iter().filter(|item| !body_inline(item));
    let inlines = items.iter().filter(|item| body_inline(item));
    toc::room::charge(blocks.chain(inlines).chain(tail))
}

/// Move the text of a finished dump behind all blocks if that takes less room.
/// Comments and breaks are settled in the order that they were counted in, and
/// frames refer to earlier ones.
fn compact(out: &mut Out) {
    if matches!(out.marks.cache, toc::Cache::Main { .. })
        && out.marks.contents.is_some()
        && !drawing::gives_way(out)
        && let [in_place, after] = charges(&out.items)
        && after < in_place
    {
        group_inlines(out, 1);
    }
}

fn group_inlines(out: &mut Out, first: usize) {
    // Inline children follow any initial text in the paragraph add and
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
        if props.get(crate::Key::wire("listStyle")).is_none() && p.implicit_bullet() {
            props.push(crate::Key::wire("listStyle"), "bullet");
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

/// A leading plain run can share the paragraph add in an outline.
/// Keep cell and list packing restricted to a single plain run.
pub(super) fn pack_text(out: &mut Out, first: usize, existing: bool) {
    if let [set, run, rest @ ..] = &mut out.items[first..]
        && (rest.is_empty()
            || out.marks.packs()
                && !existing
                && set.parent.as_deref() == Some("/body")
                && rest[0].kind.is_some())
        && (!existing || layout_only(set))
        && run.kind.as_deref() == Some(ElementKind::Run.as_str())
        && let Some(props) = &run.props
        && props.len() == 1
        // A paragraph takes literal newlines. Decode the run's soft
        // breaks before moving its text out of the run command.
        && let Some(text) = crate::batch::inline_text_props(props).get(crate::keys::TEXT)
    {
        set.props
            .get_or_insert_default()
            .push(crate::Key::wire("text"), text.clone().into_owned());
        out.items.remove(first + 1);
    }
}

fn body_inline(item: &BatchItem<'_>) -> bool {
    item.parent
        .as_deref()
        .or(item.path.as_deref())
        .is_some_and(|path| path.starts_with("/body/p["))
}

/// One literal space between words needs no expansion. Encoded references,
/// line breaks, tabs and collapsible space runs need the full ODF codec.
fn literal(text: &str) -> bool {
    let bytes = text.as_bytes();
    !text.starts_with(' ')
        && memchr::memchr3(b'\t', b'\n', 11, bytes).is_none()
        && memchr::memchr3(b'&', b'<', b'>', bytes).is_none()
        && memchr::memchr3(b'"', b'\'', b'\r', bytes).is_none()
        && memchr::memmem::find(bytes, b"  ").is_none()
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
            && literal(c.xml())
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
    if raw.len() >= blocks::CHUNK && out.marks.blocks.writing {
        let text = super::text(paragraph)?;
        run_chunks(out, path, &text);
        return Ok(true);
    }
    let plain = literal(raw);
    if plain
        && raw.len() > 1024
        && raw.len() <= marks::MAX_TEXT
        && !raw.contains('\\')
        && matches!(out.marks.cache, toc::Cache::Late { .. })
        && path.starts_with("/body/p[")
        && let Some(plan) = &mut out.marks.contents
        && let Some(item) = out.items.last()
        && item.kind.as_deref() == Some("paragraph")
        && item.props.is_none()
    {
        plan.late.push((path.to_owned(), raw.to_owned()));
        return Ok(true);
    }
    if plain {
        props.push(crate::Key::wire("text"), raw.to_owned());
    } else {
        let text = super::text(paragraph)?;
        if !text.is_empty() {
            props.push(crate::Key::wire("text"), super::break_lines(&text));
        }
    }
    // An index groups its links after the body paragraphs. Keep a lone
    // literal with its blank paragraph instead of moving a second command
    // for every unrelated paragraph through that group.
    if out.marks.packs()
        && raw.len() <= marks::MAX_TEXT
        && plain
        && path.starts_with("/body/p[")
        && let Some(item) = out.items.last_mut()
        && item.parent.as_deref() == Some("/body")
        && item.kind.as_deref() == Some("paragraph")
        && item.props.is_none()
        && props.len() == 1
    {
        item.props = Some(props);
    } else {
        out.add(path, ElementKind::Run, props);
    }
    Ok(true)
}

fn run_chunks(out: &mut Out, path: &str, text: &str) {
    // Plain words need no XML expansion. Larger runs avoid budgeting a
    // separate best-effort snapshot for every small piece of a long report.
    let chunk = if literal(text) {
        marks::MAX_TEXT / 2
    } else {
        blocks::CHUNK
    };
    let mut rest = text;
    while !rest.is_empty() {
        let (part, tail) = rest.split_at(rest.floor_char_boundary(chunk));
        out.add(
            path,
            ElementKind::Run,
            Props::new().with(crate::Key::wire("text"), super::break_lines(part)),
        );
        rest = tail;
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
    if odt.has_controls()? {
        metadata::warn(
            out,
            "dump omits Writer form fields and content controls",
            None,
        );
    }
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
        skipped |= remap(&mut out.items, &originals);
    }
    out.marks.blocks.styles = originals;
    if skipped {
        metadata::warn(
            out,
            "dump skipped ODT list styles or names due to master-page scope, unsupported formats or replay limits",
            Some("numbering"),
        );
    }
    Ok(())
}

fn remap(items: &mut [BatchItem<'static>], originals: &[u32]) -> bool {
    let mut skipped = false;
    for item in items {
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

    skipped
}
