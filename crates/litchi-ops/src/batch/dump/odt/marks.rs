//! Notes and other marks that sit between the runs of a paragraph.
use super::super::{Command, ElementKind, Node, Out, Props, Result};
use crate::format::odt::write::{link, story};
use litchi_odt::body::Attribute;

/// The longest text one command adds.
pub(super) const MAX_TEXT: usize = 1024 * 1024;

const KINDS: [&str; 3] = ["footnote", "endnote", "bookmark"];

#[derive(Default)]
pub(in crate::batch::dump) struct Marks {
    pub(in crate::batch::dump) contents: Option<Box<super::toc::Plan>>,
    pub(in crate::batch::dump) cache: super::toc::Cache,
    /// How to dump the document again, because the outline has no room.
    pub(in crate::batch::dump) retry: Option<super::toc::Cache>,
    pub(super) emitted: bool,
    pub(super) blocks: super::blocks::Plan,
    /// Without shared publications, best effort cannot replay the text alone.
    pub(super) atomic_only: bool,
    warned: u16,
    // Place comments after the text so both endpoints and reply IDs resolve.
    comments: Vec<(String, Props<'static>, std::ops::Range<usize>)>,
    // Source ends of additional replay runs, in document order.
    pub(super) extra_runs: Vec<usize>,
    // Path, trailing edge, column rather than page.
    breaks: Vec<(String, bool, bool)>,
    names: std::collections::HashMap<u32, i64>,
    pub(super) published: usize,
    added_names: Vec<u32>,
    threaded: Option<bool>,
    /// Original body paragraph count and cumulative list paragraphs.
    pub(super) lists: Vec<(usize, usize)>,
}

impl Marks {
    pub(super) fn checkpoint(&self) -> (usize, usize, usize, usize) {
        (
            self.comments.len(),
            self.breaks.len(),
            self.added_names.len(),
            self.extra_runs.len(),
        )
    }

    pub(super) fn rollback(
        &mut self,
        (comments, breaks, names, runs): (usize, usize, usize, usize),
    ) {
        self.comments.truncate(comments);
        self.breaks.truncate(breaks);
        self.extra_runs.truncate(runs);
        for id in self.added_names.drain(names..) {
            self.names.remove(&id);
        }
    }
}

fn warn(out: &mut Out, bit: u16, message: &'static str) {
    if out.marks.warned & bit == 0 {
        out.marks.warned |= bit;
        super::metadata::warn(out, message, None);
    }
}

/// Give up the marks when replaying them would exceed a limit, so that the
/// text around them still replays.
pub(super) fn remove(out: &mut Out) {
    if std::mem::take(&mut out.marks.emitted) {
        out.items.retain(|item| {
            !item
                .kind
                .as_deref()
                .is_some_and(|kind| KINDS.contains(&kind))
        });
        warn(
            out,
            1,
            "dump skipped the notes and bookmarks to keep the batch within the replay limits",
        );
    }
}

/// Whether the inline element is a note or bookmark.
pub(in crate::batch::dump) fn is_mark(kind: ElementKind) -> bool {
    matches!(
        kind,
        ElementKind::Footnote | ElementKind::Endnote | ElementKind::Bookmark | ElementKind::Comment
    )
}

/// Add the note or bookmark `node` at the end of the paragraph rebuilt at
/// `path`. `run` is the end of the content of the run before it in the source.
#[inline(never)]
pub(in crate::batch::dump) fn mark(
    out: &mut Out,
    node: &Node<'_>,
    path: &str,
    run: usize,
    doc: &super::super::Doc,
    notes: &mut [usize; 2],
) -> Result<()> {
    let kind = node.kind();
    let Some(leaf) = node.as_odt().and_then(|n| n.leaf()) else {
        out.skip(node);
        return Ok(());
    };
    if kind == ElementKind::Comment {
        return comment(out, node, leaf, path, run);
    }
    let mut props = out.props(node, kind, Command::Add, &["text", "font.latin"])?;
    if kind == ElementKind::Bookmark {
        // The outline already emitted its link targets with the plain title.
        if out.marks.blocks.heading_inlines
            && leaf
                .attribute(Attribute::Name)
                .is_some_and(|name| super::toc::index_target(&name))
        {
            return Ok(());
        }
        if leaf
            .attribute(Attribute::Name)
            .is_none_or(|name| name.is_empty() || name.len() > 1024)
        {
            out.skip(node);
            return Ok(());
        }
        if leaf.covers_range() {
            let message = "dump keeps the start of ODT bookmarks that cover text";
            warn(out, 32, message);
        }
    } else {
        if path.contains("/footnote[") || path.contains("/endnote[") {
            out.skip(node);
            return Ok(());
        }
        let ordinal = &mut notes[usize::from(kind == ElementKind::Endnote)];
        let text = super::super::text(node)?;
        // A replay refuses longer text.
        if text.len() > MAX_TEXT {
            out.skip(node);
            return Ok(());
        }
        *ordinal += 1;
        if leaf.xml().contains(":section") {
            let target = format!("{path}/{}[{ordinal}]", kind.as_str());
            if out.marks.blocks.writing {
                out.add(path, kind, Props::new());
                return super::blocks::Blocks::with_blank().walk(out, node, &target, doc, 0);
            }
            out.marks.blocks.note(node, target);
        }
        props.push(crate::Key::wire("text"), super::super::break_lines(&text));
        if story::note_loses(leaf) {
            warn(
                out,
                2,
                "dump keeps ODT notes as one numbered paragraph with the formatting that all its text shares, without named styles, own marks, lists, links, fields and other content",
            );
        }
    }
    if leaf.range().end < run {
        warn(
            out,
            4,
            "dump moved ODT notes or bookmarks to the end of the run around them",
        );
    }
    out.add(path, kind, props);
    out.marks.emitted = true;
    Ok(())
}

/// Drop the properties of a hyperlink that another already carries or that the
/// new document cannot resolve.
#[inline(never)]
pub(in crate::batch::dump) fn link(
    out: &mut Out,
    node: &Node<'_>,
    props: &mut Props<'static>,
    styles: &[String],
) {
    let mut unknown = false;
    let mut long = false;
    props.retain(&mut |key, value| match key {
        // `url` holds the target of an anchor too.
        "anchor" => false,
        "rStyle" => {
            let known = value
                .as_text()
                .is_some_and(|name| styles.iter().any(|style| style == name));
            unknown |= !known;
            known
        },
        _ => {
            let fits = value.as_text().is_none_or(|text| text.len() <= MAX_TEXT);
            long |= !fits;
            fits
        },
    });
    if long
        || node
            .as_odt()
            .and_then(|n| n.leaf())
            .is_some_and(link::loses)
    {
        warn(
            out,
            8,
            "dump keeps only the text of an ODT hyperlink and the formatting that all of it shares",
        );
    }
    if unknown {
        if !props
            .iter()
            .any(|(key, _)| matches!(key.as_str(), "color" | "underline"))
        {
            // The style showed plain text, such as an entry of a table of
            // contents. Without this, a new link gets the usual look.
            props.push(crate::Key::wire("underline"), "none");
        }
        warn(
            out,
            16,
            "dump keeps the look of ODT hyperlinks without the character style they name",
        );
    }
}

// Flattening a link shifts later boundaries in the same paragraph.
// The end may follow a link emitted after the start.
fn extra(runs: &[usize], prefix: std::ops::Range<usize>) -> usize {
    runs.partition_point(|&offset| offset <= prefix.end)
        - runs.partition_point(|&offset| offset <= prefix.start)
}

/// Keep explicit page breaks in their existing commands. A column or
/// trailing break, or a page change inferred from the master, can wait
/// until the original paragraph and its settings are safely in the dump.
pub(in crate::batch::dump) fn defer_break(
    out: &mut Out,
    node: &Node<'_>,
    path: &str,
    props: &mut Props<'static>,
) {
    let mut edge = None;
    let mut page = false;
    for (key, value) in props.iter() {
        match key.as_str() {
            "breakAfter" => edge = Some((true, value.as_text() == Some("column"))),
            "breakBefore" => edge = Some((false, value.as_text() == Some("column"))),
            "pageBreakBefore" => page = true,
            _ => {},
        }
    }
    if edge.is_none() && !page {
        return;
    }
    let leaf = node.as_odt().and_then(|n| n.leaf());
    if leaf.is_some_and(|p| p.body().has_rebound_prefixes()) {
        return;
    }
    let mut inferred = false;
    let explicit = leaf.and_then(|p| {
        let style = p.formatting_style(&p.style_name()?)?;
        let paragraph = style.resolved_properties().0;
        if paragraph.has_page_transition() {
            // Preserve the explicit auto assignment in the original command.
            inferred = paragraph.explicit_page_break_before() == Some(false)
                && paragraph.column_break(false) == Some(false);
            warn(
                out,
                16384,
                "dump omits the ODT break's page style and page number restart",
            );
        }
        paragraph.explicit_page_break_before()
    });
    let (after, column) = edge.unwrap_or((false, false));
    // With competing declarations, keep Writer's winning edge in place of
    // the original explicit break. A second edit would conflict with it.
    if explicit.is_some() && after {
        return;
    }
    if after || column || inferred || explicit.is_none() {
        out.marks.breaks.push((path.to_owned(), after, column));
    } else if edge.is_none() {
        return;
    }
    props.retain(&mut |key, _| {
        !matches!(key, "breakBefore" | "breakAfter")
            && (key != "pageBreakBefore" || explicit.is_some())
    });
}

impl Marks {
    /// The comments and breaks still to be added at the end.
    pub(super) fn waiting(&self) -> usize {
        self.comments.len() + self.breaks.len()
    }

    /// Whether text joins its paragraph, and the finished dump is measured as
    /// a whole, so that no part of it needs a check or a trial of its own.
    pub(in crate::batch::dump) fn packs(&self) -> bool {
        self.contents.is_some() && !matches!(self.cache, super::toc::Cache::Main { .. })
    }
}

/// Append comments and breaks after all commands that reconstruct the document.
/// Every reply depends only on an earlier comment, so any prefix is valid.
pub(in crate::batch::dump) fn finish(out: &mut Out) {
    if out.marks.comments.is_empty() && out.marks.breaks.is_empty() {
        super::compact(out);
        return super::toc::finish(out);
    }
    // A flattened native list inserts paragraphs in the replay. Shift
    // absolute range endpoints past all list paragraphs preceding them.
    let lists = std::mem::take(&mut out.marks.lists);
    let before = out.items.len();
    let pending = std::mem::take(&mut out.marks.comments);
    let count = pending.len();
    let breaks = std::mem::take(&mut out.marks.breaks);
    let requested = count + breaks.len();
    out.items.reserve_exact(requested);
    for (path, mut props, prefix) in pending {
        let shift = extra(&out.marks.extra_runs, prefix);
        if !lists.is_empty() || shift != 0 {
            props.retain(&mut |key, value| {
                if let crate::PropValue::Int(end) = value {
                    if key == "runEnd" {
                        *end += shift as i64;
                    } else if key == "endParagraph" {
                        let n = lists.partition_point(|(before, _)| *before < *end as usize);
                        if n != 0 {
                            *end += lists[n - 1].1 as i64;
                        }
                    }
                }
                true
            });
        }
        out.add(&path, ElementKind::Comment, props);
    }
    for (path, after, column) in breaks {
        let key = if after { "breakAfter" } else { "breakBefore" };
        let kind = if column { "column" } else { "page" };
        out.set(&path, Props::new().with(crate::Key::wire(key), kind));
    }
    if out.marks.blocks.writing {
        return;
    }
    super::metadata::limits::settle_tail(out, before);
    out.marks.published = count.min(out.items.len() - before);
    if out.marks.published < count {
        out.marks
            .names
            .retain(|_, id| *id <= out.marks.published as i64);
    }
    lost(out, requested, count, out.items.len() - before);
    super::toc::finish(out);
}

pub(super) fn lost(out: &mut Out, requested: usize, comments: usize, kept: usize) {
    if requested > comments && kept < requested {
        warn(
            out,
            8192,
            "dump skipped ODT breaks to stay within the replay limits",
        );
    }
    if kept < comments {
        warn(
            out,
            64,
            "dump skipped ODT comments to stay within the replay limits",
        );
    }
}

#[inline(never)]
fn comment(
    out: &mut Out,
    node: &Node<'_>,
    leaf: litchi_odt::body::Node<'_>,
    path: &str,
    run: usize,
) -> Result<()> {
    if leaf.body().has_rebound_prefixes() {
        out.skip(node);
        return Ok(());
    }
    let mut props = Props::new();
    let text = super::super::text(node)?;
    if text.len() > MAX_TEXT {
        warn(out, 128, "dump skipped oversized ODT comments");
        return Ok(());
    }
    let fields = [
        ("text", Some(std::borrow::Cow::Owned(text))),
        ("author", leaf.author()),
        ("date", leaf.date()),
        ("initials", leaf.initials()),
    ];
    for (key, value) in fields {
        if let Some(value) = value {
            if key == "text" {
                props.push(crate::Key::wire("text"), super::super::break_lines(&value));
                continue;
            }
            if value.len() > MAX_TEXT
                || key == "date" && litchi_odf_common::value::parse_date_time(&value).is_err()
                || key == "initials" && value.is_empty()
            {
                warn(out, 256, "dump skipped unsupported ODT comment fields");
            } else {
                props.push(crate::Key::wire(key), value.into_owned());
            }
        }
    }
    if leaf.resolved() {
        props.push(crate::Key::wire("done"), true);
    }
    if leaf.answered_comment().is_some() {
        if let Some(&id) = leaf
            .parent_comment_id()
            .and_then(|id| out.marks.names.get(&id))
        {
            props.push(crate::Key::wire("parentId"), id);
        } else {
            warn(
                out,
                512,
                "dump skipped ODT reply links to missing or later comments",
            );
        }
    }
    if leaf.children().count() > 1
        || leaf.children().any(|n| n.style_name().is_some())
        || leaf.text_nodes().any(|n| n.style_name().is_some())
    {
        warn(
            out,
            1024,
            "dump keeps ODT comment text as a single unformatted paragraph",
        );
    }
    let start = leaf.comment_start_run().unwrap_or_default();
    let end = leaf.comment_range_end();
    let (aligned, closes) = leaf.replay_boundaries(start, end.map(|v| v.0));
    // A range starting before a leading link or note uses the paragraph
    // start. runStart=0 would insert it just before the first text run.
    let whole_start = !aligned
        && leaf
            .parent()
            .is_some_and(|p| p.content_range().start == leaf.range().start);
    let exact = leaf.range().end >= run
        && (aligned || whole_start && end.is_some())
        && (end.is_none() || closes.is_some())
        && start <= 1 << 20
        && end.is_none_or(|(n, p)| {
            n <= 1 << 20 && p.is_none_or(|i| i > 0 && i <= 1 << 20 && path.starts_with("/body/p["))
        });
    if !exact {
        warn(
            out,
            2048,
            "dump kept ODT comments as points where their range or position could not be replayed",
        );
    }
    let start = start
        + leaf.parent().map_or(0, |p| {
            extra(&out.marks.extra_runs, p.range().start..leaf.range().start)
        });
    let end = end.filter(|_| exact);
    if whole_start && end.is_some() {
        props.push(crate::Key::wire("range"), true);
    } else if start <= 1 << 20 {
        props.push(crate::Key::wire("runStart"), start as i64);
        if end.is_none() {
            props.push(crate::Key::wire("range"), false);
        }
    }
    if let Some((n, p)) = end {
        props.push(crate::Key::wire("runEnd"), n as i64);
        if let Some(i) = p {
            props.push(crate::Key::wire("endParagraph"), i as i64);
        }
    }
    if *out
        .marks
        .threaded
        .get_or_insert_with(|| leaf.body().root().xml().contains(":parent-name"))
        && let Some(id) = leaf.comment_id()
    {
        if out.marks.blocks.writing {
            out.marks.added_names.push(id);
        }
        out.marks.names.insert(
            id,
            (out.marks.published + out.marks.comments.len()) as i64 + 1,
        );
    }
    out.marks
        .comments
        .push((path.to_owned(), props, closes.unwrap_or_default()));
    Ok(())
}

/// Name the inline content lost with a heading, once per dump.
pub(in crate::batch::dump) fn heading(out: &mut Out, node: &Node<'_>) -> bool {
    let Some(leaf) = node.as_odt().and_then(|n| n.leaf()) else {
        return false;
    };
    if !leaf.xml().contains(":annotation")
        && !leaf
            .style_name()
            .and_then(|name| leaf.formatting_style(&name))
            .is_some_and(|s| {
                let p = s.resolved_properties().0;
                p.has_hard_break(false) || p.has_hard_break(true)
            })
    {
        return false;
    }
    warn(
        out,
        4096,
        "dump skipped ODT headings and their comments and breaks",
    );
    true
}
