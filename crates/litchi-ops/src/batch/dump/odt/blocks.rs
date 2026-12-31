//! ODT block containers. Keep the source paths intact and count children at
//! their replay parent, including paragraphs promoted out of native lists.
use super::super::{Code, Doc, Error, children, inlines, paragraph, table};
use super::{ElementKind as K, Node, Out, Props, Result};
use crate::Key;
use crate::transaction::SemanticLimits;
use litchi_odt::body::{Attribute, Kind};

mod plan;
pub(super) use plan::Plan;
pub(in crate::batch::dump) use plan::finish;

#[derive(Default)]
pub(in crate::batch::dump) struct Blocks {
    paragraphs: usize,
    tables: usize,
    headings: usize,
    sections: usize,
    blank: bool,
    waiting: Vec<usize>,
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
    pub(in crate::batch::dump) fn with_blank() -> Self {
        Self {
            blank: true,
            ..Self::default()
        }
    }

    pub(super) fn walk(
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

    pub(in crate::batch::dump) fn block(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        doc: &Doc,
        depth: usize,
    ) -> Result<()> {
        let kind = node.kind();
        if !out.marks.blocks.writing {
            if kind == K::Paragraph {
                self.anchor(out, kind);
            } else if path != "/body" || !matches!(kind, K::List | K::ListItem) {
                self.defer(out, node, path);
                return Ok(());
            }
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
            let valid = leaf
                .attribute(Attribute::Name)
                .is_some_and(|s| !s.is_empty() && s.len() <= 1024);
            warn(out, leaf, !valid);
            if !valid {
                if depth < 20 {
                    self.walk(out, node, path, doc, depth + 1)?;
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
                // A typed value can replace a cell's sole plain run. Keep
                // its source for the text-only fallback, including the
                // original currency or percentage formatting.
                if blank
                    && out.marks.blocks.writing
                    && leaf.parent().is_some_and(|p| p.kind() == Kind::Cell)
                    && out.items.len() == at + 1
                    && out.items[at].kind.as_deref() == Some("run")
                {
                    out.marks.blocks.cells.push((at, leaf.id()));
                }
                if !blank && out.marks.blocks.writing {
                    super::pack_text(out, at, false);
                }
            },
            K::Section => {
                self.sections += 1;
                let target = format!("{path}/section[{}]", self.sections);
                let (add, set) = out.split(node, kind, &[])?;
                out.add(path, kind, add);
                Self::with_blank().walk(out, node, &target, doc, 0)?;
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
    if out.marks.blocks.writing {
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
        field_warning(out, path);
    } else {
        out.marks.blocks.field(path, gaps);
    }
    true
}

fn field_warning(out: &mut Out, path: &str) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump kept field results as ordinary text at {path}"),
    ));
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
    // Give the outline planner its chance to omit just the cache first.
    if out.marks.blocks.is_empty()
        || out.items.len() <= limit
        || out
            .marks
            .contents
            .as_ref()
            .is_some_and(|plan| plan.can_omit())
    {
        return Ok(());
    }
    let Some(leaf) = body.as_odt().and_then(|node| node.leaf()) else {
        return Ok(());
    };
    out.items.truncate(first);
    out.warnings.truncate(warnings);
    // All deferred paths belong to the discarded body, including those
    // for table cells and cached index entries. Retain only the prefix.
    *out = Out {
        items: std::mem::take(&mut out.items),
        warnings: std::mem::take(&mut out.warnings),
        ..Out::new(out.format)
    };
    out.warnings.push(Error::new(Code::UnsupportedElement,
        "dump combined ODT paragraphs without styles, some heading levels, live indexes, list numbering, table layout, drawings, notes or marks to stay within replay limits"));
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
        let mut end = rest.floor_char_boundary(CHUNK);
        if end < rest.len()
            && let Some(pos) = rest[..end].rfind(char::is_whitespace)
            && pos > 0
        {
            end = pos;
        }
        let (chunk, tail) = rest.split_at(end);
        out.add(
            "/body",
            K::Paragraph,
            Props::new().with(Key::wire("text"), chunk.replace('\u{b}', "\n")),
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

#[cfg(test)]
#[test]
fn optional_tables_do_not_trigger_comment_trials() {
    use crate::batch::dump::trial::REPLAYS;
    let cell = "<table:table-cell><text:p>v</text:p></table:table-cell>".repeat(3);
    let rows = format!("<table:table-row>{cell}</table:table-row>").repeat(5);
    let mut blocks =
        "<text:p>a<office:annotation><text:p>comment</text:p></office:annotation></text:p>"
            .repeat(50);
    for i in 0..100 {
        blocks.push_str(&format!(r#"<text:section text:name="S{i}"><text:p>x</text:p><table:table table:name="T{i}">{rows}</table:table></text:section>"#));
    }
    let xml = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text>{blocks}</office:text></office:body></office:document>"#
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("comment"))
            .count(),
        50
    );
}

#[cfg(test)]
#[test]
fn defaults_on_combined_section_text_need_no_trial() {
    use crate::batch::dump::trial::REPLAYS;
    let heading = format!(
        r#"<text:h text:outline-level="1">{}</text:h>"#,
        "x".repeat(1800)
    );
    let xml = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0">
        <office:styles><style:default-style style:family="paragraph"><style:text-properties fo:font-size="12pt"/></style:default-style></office:styles>
        <office:body><office:text>{}<text:section text:name="S">{}</text:section></office:text></office:body></office:document>"#,
        "<text:p>x</text:p>".repeat(10_005),
        heading.repeat(360)
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert!(dump.items().iter().any(|item| {
        item.props
            .as_ref()
            .is_some_and(|p| p.get(Key::wire("docDefaults.fontSize")).is_some())
    }));
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("heading"))
            .count(),
        360
    );
}

#[cfg(test)]
#[test]
fn section_and_field_omissions_do_not_report_nonexistent_marks() {
    let xml = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
        <office:body><office:text><text:p>a<text:page-number>7</text:page-number>b</text:p>
        {}<text:section text:name="Tail"><text:p>End</text:p></text:section>
        </office:text></office:body></office:document>"#,
        "<text:p>z</text:p>".repeat(4998)
    );
    let dump = crate::open_bytes(xml.into_bytes()).unwrap().dump().unwrap();
    let warned = |s: &str| dump.warnings().iter().any(|w| w.message().contains(s));
    assert!(warned("field results") && warned("Tail"));
    assert!(!warned("comments") && !warned("breaks"));
}
