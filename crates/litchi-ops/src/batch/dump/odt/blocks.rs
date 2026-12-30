//! ODT block containers. Keep the source paths intact and count children at
//! their replay parent, including paragraphs promoted out of native lists.
use super::super::{Code, Doc, Error, children, inlines, paragraph, table};
use super::{ElementKind as K, Node, Out, Props, Result};
use crate::Key;
use crate::transaction::SemanticLimits;
use litchi_odt::body::{Attribute, Kind};

/// A smaller replay can reuse the same walk and source ordinals.
#[derive(Default)]
pub(super) struct Budget {
    pub(super) expanded: bool,
    sections: bool,
    oversized: bool,
    pub(super) limited: bool,
    plain_cells: bool,
}

#[derive(Default)]
pub(in crate::batch::dump) struct Blocks {
    paragraphs: usize,
    tables: usize,
    headings: usize,
    sections: usize,
    blank: bool,
}

impl Blocks {
    pub(in crate::batch::dump) fn body(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        doc: &Doc,
        paragraphs: &mut usize,
        tables: &mut usize,
    ) -> Result<()> {
        self.paragraphs = *paragraphs;
        self.tables = *tables;
        self.block(out, node, "/body", doc, 0)?;
        // Comment endpoints are numbered among direct body paragraphs.
        if self.paragraphs != *paragraphs {
            let expanded = out.marks.lists.last().map_or(0, |pair| pair.1);
            out.marks.lists.push((
                *paragraphs - expanded,
                expanded + self.paragraphs - *paragraphs,
            ));
        }
        *paragraphs = self.paragraphs;
        *tables = self.tables;
        Ok(())
    }

    /// Sections, cells and notes are created with one empty paragraph.
    pub(in crate::batch::dump) fn story(
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        doc: &Doc,
    ) -> Result<()> {
        if out.marks.blocks.plain_cells
            && node.kind() == K::Cell
            && node.as_odt().and_then(|n| n.leaf()).is_some_and(|cell| {
                ![
                    ":section",
                    ":note",
                    ":frame",
                    ":annotation",
                    ":table ",
                    ":h ",
                    ":a ",
                ]
                .iter()
                .any(|tag| cell.xml().contains(tag))
            })
        {
            let value = super::super::text(node)?;
            if value.len() <= CHUNK && !value.is_empty() {
                out.add(
                    &format!("{path}/p[1]"),
                    K::Run,
                    Props::new().with(Key::wire("text"), super::super::break_lines(&value)),
                );
                return Ok(());
            }
        }
        Self {
            blank: true,
            ..Self::default()
        }
        .walk(out, node, path, doc, 0)
    }

    fn walk(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        doc: &Doc,
        depth: usize,
    ) -> Result<()> {
        for child in children(node) {
            self.block(out, &child?, path, doc, depth)?;
        }
        Ok(())
    }

    fn block(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        doc: &Doc,
        depth: usize,
    ) -> Result<()> {
        let kind = node.kind();
        if kind == K::Section || kind == K::Heading || (kind != K::Paragraph && path != "/body") {
            out.marks.blocks.expanded = true;
        }
        if matches!(kind, K::List | K::ListItem) {
            if depth < 20 {
                self.walk(out, node, path, doc, depth + 1)?;
            } else {
                out.marks.blocks.oversized = true;
            }
            return Ok(());
        }
        let Some(leaf) = node.as_odt().and_then(|n| n.leaf()) else {
            return Ok(());
        };
        if kind == K::Section {
            out.marks.blocks.sections = true;
            let name = leaf.attribute(Attribute::Name);
            let protected = leaf.attribute(Attribute::Protected).is_some();
            let hidden = leaf.attribute(Attribute::Display);
            let valid = name
                .as_deref()
                .is_some_and(|s| !s.is_empty() && s.len() <= 1024)
                && !(out.marks.blocks.limited && !protected && hidden.is_none());
            warn(out, leaf, !valid);
            if !valid {
                if depth < 20 {
                    let old = out.marks.blocks.plain_cells;
                    out.marks.blocks.plain_cells = out.marks.blocks.limited;
                    self.walk(out, node, path, doc, depth + 1)?;
                    out.marks.blocks.plain_cells = old;
                } else {
                    out.marks.blocks.oversized = true;
                }
                return Ok(());
            }
        }
        if matches!(kind, K::Section | K::Table) && path.matches('/').count() > 20 {
            out.marks.blocks.oversized = true;
            return Ok(());
        }
        let blank = std::mem::take(&mut self.blank);
        if blank && kind != K::Paragraph {
            // A leading table or heading must precede even the first paragraph.
            out.remove(&format!("{path}/p[1]"));
        }
        match kind {
            K::Paragraph => {
                if leaf.content_range().len() > super::marks::MAX_TEXT
                    && !leaf.children().all(|c| c.kind() == Kind::Text)
                {
                    out.marks.blocks.oversized = true;
                }
                self.paragraphs += 1;
                let target = format!("{path}/p[{}]", self.paragraphs);
                let at = out.items.len();
                paragraph(out, node, path, &target, blank, doc)?;
                if !blank && (path != "/body" || depth > 0 && out.marks.blocks.expanded) {
                    super::pack_text(out, at, false);
                    if out.marks.blocks.plain_cells
                        && let Some(props) = &mut out.items[at].props
                    {
                        props.retain(&mut |key, _| {
                            matches!(key, "text" | "listStyle" | "numLevel" | "numId" | "start")
                        });
                    }
                }
            },
            K::Section => {
                self.sections += 1;
                let target = format!("{path}/section[{}]", self.sections);
                let (add, set) = out.split(node, kind, &[])?;
                out.add(path, kind, add);
                Self::story(out, node, &target, doc)?;
                out.set(&target, set);
            },
            K::Table => {
                self.tables += 1;
                table(out, node, path, self.tables, doc)?;
            },
            K::Heading => {
                let level = leaf
                    .attribute(Attribute::OutlineLevel)
                    .and_then(|v| v.parse::<i64>().ok())
                    .filter(|v| (1..=10).contains(v));
                if let Some(level) = level {
                    self.headings += 1;
                    let target = format!("{path}/h[{}]", self.headings);
                    let props = Props::new().with(Key::wire("level"), level);
                    out.add(path, kind, props);
                    inlines(out, node, &target, doc)?;
                    if leaf.style_name().is_some() {
                        out.warnings.push(Error::new(
                            Code::UnsupportedProperty,
                            format!(
                                "dump kept the text and inline marks (including comments) of the heading at {} without its paragraph style or breaks",
                                node.positional_path()
                            ),
                        ));
                    }
                } else {
                    self.paragraphs += 1;
                    out.add(path, K::Paragraph, Props::new());
                    inlines(out, node, &format!("{path}/p[{}]", self.paragraphs), doc)?;
                    out.warnings.push(Error::new(Code::UnsupportedProperty,
                        format!("dump kept the heading at {} without its invalid or missing outline level",node.positional_path())));
                }
            },
            _ => out.skip(node),
        }
        Ok(())
    }
}

fn warn(out: &mut Out, leaf: litchi_odt::body::Node<'_>, flat: bool) {
    let name = leaf.attribute(Attribute::Name).unwrap_or_default();
    let mut losses = Vec::new();
    let prefix = leaf.children().next().map_or(leaf.xml(), |n| {
        &leaf.xml()[..n.range().start - leaf.range().start]
    });
    if flat {
        losses.push("the section boundary");
    }
    if leaf.style_name().is_some() {
        losses.push("section styles and columns");
    }
    if flat && leaf.attribute(Attribute::Protected).is_some() || prefix.contains(":protection-key")
    {
        losses.push("section protection or its key");
    }
    if prefix.contains(":section-source") || prefix.contains(":dde-source") {
        losses.push("external links");
    }
    if leaf.xml().contains(":table-of-content") {
        losses.push("the live table of contents (only cached text is available)");
    }
    let display = leaf.attribute(Attribute::Display);
    if display.as_deref() == Some("condition") || prefix.contains(":is-hidden") {
        losses.push("conditional visibility");
    }
    let hidden =
        matches!(display.as_deref(), Some("none" | "condition")) || prefix.contains(":is-hidden");
    if losses.is_empty() && !hidden {
        return;
    }
    let mut message = format!("ODT section {name:?}");
    if !losses.is_empty() {
        message.push_str(" replays without ");
        message.push_str(&losses.join(", "));
    }
    if hidden {
        message.push_str(if flat {
            ". Its hidden text becomes visible"
        } else {
            ". Word may display hidden text"
        });
    }
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, message));
}

/// Preserve both the styled runs and the otherwise unaddressable results.
pub(in crate::batch::dump) fn field_text(
    out: &mut Out,
    first: usize,
    node: &Node<'_>,
    path: &str,
    content: &str,
) -> bool {
    if content.len() > super::marks::MAX_TEXT
        || out.items[first..]
            .iter()
            .any(|i| i.kind.as_deref() != Some("run"))
    {
        return false;
    }
    let Some(gaps) = node
        .as_odt()
        .and_then(|n| n.leaf())
        .and_then(|n| n.field_results(content))
    else {
        return false;
    };
    let mut runs = out.items.split_off(first).into_iter();
    let mut done = 0;
    for (before, text) in gaps {
        out.items.extend(runs.by_ref().take(before - done));
        done = before;
        out.add(
            path,
            K::Run,
            Props::new().with(Key::wire("text"), super::super::break_lines(&text)),
        );
    }
    out.items.extend(runs);
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!(
            "dump kept field results as ordinary text at {}",
            node.positional_path()
        ),
    ));
    true
}

/// A section's paragraphs cannot join a batch of body appends. When
/// their separate snapshots would exhaust the replay budget, promote
/// the text and keep room for earlier pictures, marks and stories.
pub(in crate::batch::dump) fn fit(
    out: &mut Out,
    node: &Node<'_>,
    doc: &Doc,
    blank: &crate::File,
    warnings: usize,
) -> Result<()> {
    if !out.marks.blocks.expanded
        || super::history::fits(
            out,
            blank,
            0,
            SemanticLimits::default().max_snapshot_bytes(),
        )?
    {
        return Ok(());
    }
    if out.marks.blocks.sections {
        out.items.truncate(1);
        out.warnings.truncate(warnings);
        out.marks = Default::default();
        out.frames = Default::default();
        out.omitted_odt = 0;
        out.omitted_odt_urls = false;
        out.list_counts = Default::default();
        out.marks.blocks.limited = true;
        out.warnings.push(Error::new(Code::UnsupportedProperty, "dump simplified ODT section formatting and list and paragraph layout in table cells to stay within replay limits"));
        super::super::body(out, node, "/body", doc, true)?;
    }
    out.marks.blocks.limited = true;
    Ok(())
}

/// With more blocks than commands, keep visible text in order. A single
/// long text node can also exceed both the wire and XML patch limits.
/// Bound each chunk even if every character expands into a whitespace tag.
pub(in crate::batch::dump) fn compact(
    out: &mut Out,
    body: &Node<'_>,
    first: usize,
    warnings: usize,
) -> Result<()> {
    let limit = SemanticLimits::default().max_operations();
    if !out.marks.blocks.expanded || out.items.len() <= limit && !out.marks.blocks.oversized {
        return Ok(());
    }
    let Some(leaf) = body.as_odt().and_then(|node| node.leaf()) else {
        return Ok(());
    };
    out.items.truncate(first);
    out.warnings.truncate(warnings);
    out.marks = Default::default();
    out.marks.blocks.limited = true;
    out.frames = Default::default();
    out.omitted_odt = 0;
    out.warnings.push(Error::new(Code::UnsupportedElement,
        "dump combined ODT paragraphs without styles, some heading levels, list numbering, table layout, drawings, notes or marks to stay within replay limits"));
    let mut until = 0;
    let mut text = String::new();
    for n in leaf.body().nodes() {
        if n.kind() == Kind::Section {
            warn(out, n, true);
        }
        if n.range().start < until {
            continue;
        }
        let heading = n.kind() == Kind::Heading;
        if !heading && n.kind() != Kind::Paragraph {
            continue;
        }
        until = n.range().end;
        let content = n.text().map_err(crate::format::odt::core_error)?;
        if heading
            && content.len() < CHUNK
            && !content.contains(['\n', '\r'])
            && out.items.len() < limit / 2
            && let Some(level) = n
                .attribute(Attribute::OutlineLevel)
                .and_then(|v| v.parse::<i64>().ok())
                .filter(|v| (1..=10).contains(v))
        {
            flush(out, &mut text);
            out.add(
                "/body",
                K::Heading,
                Props::new()
                    .with(Key::wire("level"), level)
                    .with(Key::wire("text"), content.into_owned()),
            );
        } else {
            // Start a new batch paragraph at a source paragraph boundary.
            if text.len() + content.len() >= CHUNK {
                flush(out, &mut text);
            }
            if !text.is_empty() {
                text.push('\n');
            }
            text.push_str(&content);
        }
    }
    flush(out, &mut text);
    Ok(())
}

pub(super) const CHUNK: usize = 64 * 1024;

fn flush(out: &mut Out, text: &mut String) {
    let mut rest = text.as_str();
    while !rest.is_empty() {
        let (chunk, tail) = rest.split_at(rest.floor_char_boundary(CHUNK));
        out.add(
            "/body",
            K::Paragraph,
            Props::new().with(Key::wire("text"), chunk.to_owned()),
        );
        rest = tail;
    }
    text.clear();
}

#[cfg(test)]
#[test]
fn short_section_beside_body_paragraphs_needs_no_trial() {
    use crate::batch::dump::trial::REPLAYS;
    let xml = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text>{}<text:section text:name="End"><text:p>Tail</text:p></text:section></office:text></office:body></office:document>"#,
        "<text:p>Body</text:p>".repeat(700)
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("section"))
    );
}
