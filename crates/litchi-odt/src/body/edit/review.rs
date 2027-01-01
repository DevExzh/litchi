//! Review selected declarations and their live markers together.
mod formatting;
mod lists;
mod paragraph;
mod rows;
mod spaces;

use super::{AuthoredXmlFragment, Claim, NodeId, toc::split};
use super::{
    Body, BodyEdits, Kind, Node, Ns, Result, apply_attribute, direct_children, end_tag, open_form,
    xml,
};
use crate::parser::ChangeType;
use litchi_core::Error;
use std::collections::HashMap;
use std::ops::Range;

/// Reuse the package publisher that preserves every untouched ZIP entry.
/// A text change can also invalidate formula results in the same part.
pub(super) fn candidate(
    xml: &str,
    regular: &[super::Splice],
    reviews: &[(Range<usize>, AuthoredXmlFragment)],
) -> Option<String> {
    if reviews.is_empty() {
        return super::layout::candidate(xml, regular);
    }
    let mut all = Vec::with_capacity(regular.len() + reviews.len());
    for splice in regular {
        all.push(super::Splice {
            range: splice.range.clone(),
            bytes: splice.bytes.clone(),
            start_tag: splice.start_tag,
        });
    }
    for (range, fragment) in reviews {
        all.push(super::Splice {
            range: range.clone(),
            bytes: std::str::from_utf8(fragment.bytes()).ok()?.to_owned(),
            start_tag: false,
        });
    }
    super::named::sort_splices(&mut all);
    if all
        .windows(2)
        .any(|pair| pair[1].range.start < pair[0].range.end)
    {
        return None;
    }
    super::layout::candidate(xml, &all)
}

/// ZIP preservation needs a canonical archive. If it falls back to a
/// whole-part diff that cannot reproduce a producer's whitespace, give the
/// normal package writer the original checked ranges instead.
pub(super) fn publish(
    package: &crate::core::OwnedPackage,
    part: super::XmlSourcePart,
    xml: &str,
    edits: &[(Range<usize>, AuthoredXmlFragment)],
) -> Result<Vec<u8>> {
    let publication = || {
        let mut out = super::XmlSplicePublication::new(part.clone());
        for (span, fragment) in edits {
            let proof = part.checked_range(span.clone(), &part.bytes()[span.clone()])?;
            out.replace(proof, fragment.clone())?;
        }
        Ok::<_, Error>(out)
    };
    if let Ok(bytes) =
        litchi_odf_common::package::replace_content_xml_spliced(package, xml, publication()?)
        && bytes.len() <= super::MAX_PACKAGE_BYTES
    {
        return Ok(bytes);
    }
    crate::core::rebuild_package_with_xml_splices(
        package,
        vec![publication()?],
        super::MAX_PACKAGE_BYTES,
    )
}

fn unsupported() -> Error {
    Error::Unsupported("review this ODT change in Writer because its markers or formatting cannot be safely separated".into())
}

fn source(range: &Range<u32>) -> Range<usize> {
    range.start as usize..range.end as usize
}

/// Writer stores deleted text as paragraphs. The first continues the live
/// paragraph, the last takes its suffix. Tables between them stay intact.
fn restore(deletion: &str, parent: Node<'_>) -> Result<String> {
    let p = parent.body().prefixes();
    let (_, inner) = split(deletion);
    let blocks = direct_children(inner)?;
    let mut content = blocks
        .iter()
        .skip_while(|(name, _)| p.is(name.as_bytes(), Ns::Office, "change-info"));
    let Some((first_name, first)) = content.next() else {
        return Ok(String::new());
    };
    let (last_name, last) = blocks.last().ok_or_else(unsupported)?;
    let para = |name: &str| matches!(p.resolve(name.as_bytes()), Some((Ns::Text, b"p" | b"h")));
    if !matches!(parent.kind(), Kind::Paragraph | Kind::Heading) {
        if parent.kind() == Kind::Body {
            return Ok(inner[first.start..last.end].into());
        }
        return Err(unsupported());
    }
    if blocks
        .iter()
        .any(|(name, _)| p.is(name.as_bytes(), Ns::Text, "list"))
    {
        if first != last {
            return Err(unsupported());
        }
        return lists::restore(parent, &inner[first.clone()]);
    }
    let mut out = String::new();
    let (tag, _) = split(&inner[first.clone()]);
    let mut start = first.start;
    if para(first_name) {
        start += tag.len();
        if first != last && xml::tag_name(tag) != xml::tag_name(parent.start_tag()) {
            return Err(unsupported());
        }
        if tag.ends_with("/>") && first != last {
            out.push_str(&end_tag(parent.start_tag()));
        }
    } else {
        out.push_str(&end_tag(parent.start_tag()));
    }
    if para(last_name) {
        let (tag, text) = split(&inner[last.clone()]);
        if first != last {
            if xml::tag_name(tag) != xml::tag_name(parent.start_tag()) {
                return Err(unsupported());
            }
            out.push_str(&inner[start..last.start]);
            out.push_str(&open_form(tag));
        }
        out.push_str(text);
    } else {
        out.push_str(&inner[start..last.end]);
        out.push_str(parent.start_tag());
    }
    spaces::protect_leading(p, &mut out);
    Ok(out)
}

fn unformat(parent: Node<'_>, range: &str, declaration: &str, reset: bool) -> Result<String> {
    let p = parent.body().prefixes();
    let (tag, _) = split(declaration);
    let prior = xml::attribute(tag, p, Ns::Loext, "style-name")
        .or_else(|| xml::attribute(tag, p, Ns::Text, "style-name"));
    let mut out = String::new();
    let mut at = 0;
    for (name, child) in direct_children(range)? {
        if !p.is(name.as_bytes(), Ns::Text, "span") {
            continue;
        }
        out.push_str(&range[at..child.start]);
        let (tag, text) = split(&range[child.clone()]);
        let text = formatting::without_override(parent, text)?;
        let mut tag = tag.to_owned();
        apply_attribute(&mut tag, p, Ns::Text, "style-name", prior.as_deref());
        if xml::attributes(&tag).next().is_none() {
            out.push_str(text);
        } else {
            out.push_str(&tag);
            if !tag.ends_with("/>") {
                out.push_str(text);
                out.push_str(&end_tag(&tag));
            }
        }
        at = child.end;
    }
    out.push_str(&range[at..]);
    if at == 0 && prior.is_none() && !reset && parent.kind() != Kind::Span {
        return Err(unsupported());
    }
    if at == 0
        && let Some(style) = prior
    {
        let mut span = String::new();
        p.tag(&mut span, "<", Ns::Text, "span", ">");
        apply_attribute(&mut span, p, Ns::Text, "style-name", Some(&style));
        out = format!("{span}{out}{}", end_tag(&span));
    }
    if parent.kind() == Kind::Span {
        let span = parent.start_tag();
        if xml::attributes(span).any(|(key, _)| !p.is(key.as_bytes(), Ns::Text, "style-name")) {
            return Err(unsupported());
        }
        out = format!("{}{out}{span}", end_tag(span));
    }
    Ok(out)
}

#[derive(Clone, Copy)]
struct Selected<'a> {
    kind: ChangeType,
    declaration: &'a str,
    deleted: Option<&'a str>,
    inserted: bool,
    found: bool,
}

/// Deleted content may include a paragraph boundary. Audit each token
/// before joining it to the live paragraph. Publication checks the complete
/// document with its original namespace bindings.
fn fragment(edits: &mut BodyEdits, body: Body<'_>, value: &str) -> Result<AuthoredXmlFragment> {
    use quick_xml::events::Event;
    let mut out = AuthoredXmlFragment::deletion();
    if value.is_empty() {
        return Ok(out);
    }
    let mut reader = quick_xml::Reader::from_str(value);
    reader.config_mut().allow_unmatched_ends = true;
    reader.config_mut().check_end_names = false;
    let mut start = 0;
    let mut inline_end = false;
    loop {
        let event = reader.read_event().map_err(|_| unsupported())?;
        let end = reader.buffer_position() as usize;
        let token = &value[start..end];
        let after_inline = inline_end;
        inline_end = matches!(&event, Event::End(tag) if matches!(
            body.prefixes().resolve(tag.name().as_ref()),
            Some((Ns::Text, b"span" | b"a") | (Ns::Draw, b"frame"))
        ));
        let part = match event {
            Event::Eof => break,
            Event::Start(tag) if body.prefixes().is(tag.name().as_ref(), Ns::Text, "note") => {
                let mut note = token.to_owned();
                edits.restore_note_id(body, &mut note);
                AuthoredXmlFragment::start_tag(note)
            },
            Event::Start(_) => AuthoredXmlFragment::start_tag(token),
            Event::End(_) => AuthoredXmlFragment::end_tag(token),
            // Writer folds indentation after a run into one text space.
            // Between blocks (including deleted notes) it has no text value.
            Event::Text(_) if after_inline && token.trim_ascii().is_empty() => {
                AuthoredXmlFragment::text("&#32;")
            },
            Event::Text(_) if token.trim().is_empty() && token.contains('\n') => {
                start = end;
                continue;
            },
            Event::Text(_) if token == " " => AuthoredXmlFragment::text("&#32;"),
            Event::Text(_) | Event::GeneralRef(_) => AuthoredXmlFragment::text(token),
            _ => AuthoredXmlFragment::markup(token),
        };
        out.append(part.map_err(|_| unsupported())?);
        start = end;
    }
    Ok(out)
}

impl BodyEdits {
    fn replace_revision(&mut self, body: Body<'_>, range: Range<usize>, bytes: &str) -> Result<()> {
        let fragment = fragment(self, body, bytes)?;
        let id = NodeId(u32::MAX - (self.reviews.len() + self.fields.len()) as u32);
        self.claim(body, id, range.clone(), Claim::Whole)?;
        self.reviews.push((range, fragment));
        Ok(())
    }

    /// Give an empty paragraph that the edit before `at` leaves open the tag of
    /// the paragraph whose text follows.
    fn reopen(&mut self, body: Body<'_>, at: usize, tag: &str) -> Result<bool> {
        let Some((range, held)) = self.reviews.last() else {
            return Ok(false);
        };
        let text = std::str::from_utf8(held.bytes()).map_err(|_| unsupported())?;
        let Some(start) = text.rfind('<').filter(|_| range.end == at) else {
            return Ok(false);
        };
        let open = &text[start..];
        if open.ends_with("/>")
            || !open.ends_with('>')
            || !matches!(
                body.prefixes().resolve(xml::tag_name(open).as_bytes()),
                Some((Ns::Text, b"p" | b"h"))
            )
        {
            return Ok(false);
        }
        let value = format!("{}{tag}", &text[..start]);
        let fragment = fragment(self, body, &value)?;
        if let Some(edit) = self.reviews.last_mut() {
            edit.1 = fragment;
        }
        Ok(true)
    }

    #[inline(never)]
    pub(crate) fn review(
        &mut self,
        body: Body<'_>,
        selection: Option<&[&str]>,
        reject: bool,
    ) -> Result<()> {
        let all;
        let ids = match selection {
            Some(ids) => ids,
            None => {
                all = body
                    .revisions()?
                    .iter()
                    .map(|c| c.id.as_str())
                    .collect::<Vec<_>>();
                &all
            },
        };
        let mut blocked = 0;
        self.apply_review(body, ids, reject, selection.is_none(), &mut blocked)
            .map_err(|error| {
                let Error::Unsupported(reason) = error else {
                    return error;
                };
                if let Some(&id) = ids.get(blocked)
                    && let Ok(changes) = body.revisions()
                    && let Some((i, change)) = changes.iter().enumerate().find(|(_, c)| c.id == id)
                {
                    return Error::Unsupported(format!(
                        "/revision[{}] ({}) — {reason}",
                        i + 1,
                        change.review_label()
                    ));
                }
                Error::Unsupported(reason)
            })
    }

    fn apply_review(
        &mut self,
        body: Body<'_>,
        ids: &[&str],
        reject: bool,
        all: bool,
        blocked: &mut usize,
    ) -> Result<()> {
        let index = body.tree().revisions.as_ref().ok_or_else(unsupported)?;
        let xml = body.content();
        let prefixes = body.prefixes();
        let changes = index.read(xml)?;
        if let Some(message) = body.revision_warning() {
            return Err(Error::Unsupported(format!(
                "{message}. Repair the incomplete revision in Writer before reviewing changes"
            )));
        }
        if changes.protection_key.is_some() {
            return Err(Error::Unsupported(
                "turn off tracked-change protection in Writer before reviewing changes".into(),
            ));
        }
        let mut positions = HashMap::with_capacity(ids.len());
        for (i, &id) in ids.iter().enumerate() {
            positions.insert(id, i);
        }
        let mut selected = vec![None; ids.len()];
        let mut saved_styles = HashMap::new();
        for region in &index.regions {
            let span = source(region);
            let (tag, inner) = split(&xml[span.clone()]);
            let id = xml::attribute(tag, prefixes, Ns::Text, "id")
                .or_else(|| xml::attribute(tag, prefixes, Ns::Xml, "id"))
                .ok_or_else(unsupported)?;
            if reject
                && inner.contains("format-change")
                && inner.contains("deletion")
                && let Some(style) = formatting::saved_span(body, inner)?
            {
                saved_styles.insert(id.clone(), style);
            }
            if let Some(&i) = positions.get(id.as_ref()) {
                *blocked = i;
                let mut children = direct_children(inner)?.into_iter();
                let (name, range) = children.next().ok_or_else(unsupported)?;
                let next = children.next();
                let inserted = next
                    .as_ref()
                    .is_some_and(|(n, _)| prefixes.is(n.as_bytes(), Ns::Text, "insertion"));
                let deleted = next
                    .filter(|(n, _)| prefixes.is(n.as_bytes(), Ns::Text, "deletion"))
                    .map(|(_, r)| &inner[r]);
                if children.next().is_some() {
                    return Err(unsupported());
                }
                let kind = match prefixes.resolve(name.as_bytes()) {
                    Some((Ns::Text, b"insertion")) => ChangeType::Insertion,
                    Some((Ns::Text, b"deletion")) => ChangeType::Deletion,
                    Some((Ns::Text, b"format-change")) => ChangeType::FormatChange,
                    _ => return Err(unsupported()),
                };
                let declaration = &inner[range.clone()];
                // Rejecting one deletion uncovers the insertion below it.
                // Reject All disposes of both layers at the same marker.
                let span = if reject && !all && inserted && kind == ChangeType::Deletion {
                    let base = span.start + tag.len();
                    base + range.start..base + range.end
                } else {
                    span
                };
                selected[i] = Some(Selected {
                    kind,
                    declaration,
                    deleted,
                    inserted,
                    found: false,
                });
                self.replace_revision(body, span, "")?;
            }
        }
        let removed = rows::remove(self, body, &positions, &selected, reject, blocked)?;
        let mut removed = removed.iter().peekable();
        let mut open: Option<(usize, Range<usize>, Node<'_>)> = None;
        let mut nested = Vec::new();
        let first_marker = self.reviews.len();
        let mut last_style = None;

        for (marker, parent, direct) in &index.markers {
            let mut span = source(marker);
            let tag = &xml[span.clone()];
            let name = xml::tag_name(tag);
            if !tag.ends_with("/>") {
                let close = end_tag(tag);
                if !xml[span.end..].starts_with(&close) {
                    return Err(unsupported());
                }
                span.end += close.len();
            }
            let id =
                xml::attribute(tag, prefixes, Ns::Text, "change-id").ok_or_else(unsupported)?;
            let position = positions.get(id.as_ref()).copied();
            let inherited = last_style.take().filter(|(end, _, _)| {
                *end == span.start && xml::tag_name_local(name.as_bytes()) == b"change"
            });
            if let Some(&style) = saved_styles.get(id.as_ref()) {
                last_style = Some((span.end, style, position));
            }
            let Some(i) = position else {
                if let Some((_, _, Some(previous))) = inherited {
                    *blocked = previous;
                    return Err(Error::Unsupported("reject the neighbouring deletions together in Writer to preserve their shared formatting".into()));
                }
                if open.is_some() {
                    return Err(unsupported());
                }
                continue;
            };
            while removed.peek().is_some_and(|r| r.end <= span.start) {
                removed.next();
            }
            if removed.peek().is_some_and(|r| r.contains(&span.start)) {
                selected[i].as_mut().ok_or_else(unsupported)?.found = true;
                continue;
            }
            if let Some((held, _, _)) = &open {
                // An inserted footnote can have its own tracked insertions.
                // Rejecting both removes the outer range exactly once.
                if *held != i {
                    if selected[*held].is_none_or(|outer| outer.kind != ChangeType::Insertion) {
                        return Err(unsupported());
                    }
                    let inner = selected[i].as_mut().ok_or_else(unsupported)?;
                    if inner.kind != ChangeType::Insertion {
                        return Err(unsupported());
                    }
                    inner.found = true;
                    match xml::tag_name_local(name.as_bytes()) {
                        b"change-start" => nested.push(i),
                        b"change-end" if nested.pop() == Some(i) => {},
                        _ => return Err(unsupported()),
                    }
                    continue;
                }
                if !nested.is_empty() {
                    return Err(unsupported());
                }
            }
            *blocked = i;
            let change = selected[i].as_mut().ok_or_else(unsupported)?;
            // Some Writer files keep deleted text in the body. Accepting
            // that range removes it, just like rejecting an insertion.
            let local = xml::tag_name_local(name.as_bytes());
            let ranged = change.kind == ChangeType::Deletion && local != b"change";
            let kind = if ranged {
                ChangeType::Insertion
            } else {
                change.kind
            };
            if reject && change.found && kind == ChangeType::Deletion {
                return Err(unsupported());
            }
            change.found = true;
            if kind == ChangeType::FormatChange
                && local == b"change"
                && let Some(deletion) = change.deleted
            {
                let parent = body.node(*parent).ok_or_else(unsupported)?;
                let mut restored = restore(deletion, parent)?;
                if reject {
                    restored = unformat(parent, &restored, change.declaration, false)?;
                }
                self.changed_input(parent);
                self.replace_revision(body, span, &restored)?;
                continue;
            }
            if reject && change.inserted && kind == ChangeType::Deletion {
                if all {
                    self.replace_revision(body, span, "")?;
                } else {
                    let parent = body.node(*parent).ok_or_else(unsupported)?;
                    let content = restore(change.declaration, parent)?;
                    let mut value = String::new();
                    for (local, following) in
                        [("change-start", content.as_str()), ("change-end", "")]
                    {
                        prefixes.tag(&mut value, "<", Ns::Text, local, "");
                        super::push_attribute(
                            &mut value,
                            prefixes,
                            Ns::Text,
                            "change-id",
                            id.as_ref(),
                        );
                        value.push_str("/>");
                        value.push_str(following);
                    }
                    self.changed_input(parent);
                    self.replace_revision(body, span, &value)?;
                }
                continue;
            }
            // The same range holds the insertion below a rejected deletion.
            // It keeps its marks, or disappears when rejecting all.
            let layered = reject && ranged && change.inserted;
            if layered && !all {
                continue;
            }
            if reject == ranged && !layered {
                let replacement = if kind == ChangeType::Deletion && *direct {
                    paragraph::accept_break(
                        self,
                        body.node(*parent).ok_or_else(unsupported)?,
                        &mut span,
                        change.declaration,
                    )?
                } else {
                    None
                };
                self.replace_revision(body, span, replacement.as_deref().unwrap_or_default())?;
                continue;
            }
            let parent = body.node(*parent).ok_or_else(unsupported)?;
            // Invalidate scalar results only when changing the live text.
            if kind != ChangeType::FormatChange {
                self.changed_input(parent);
            }
            let paragraph = |node: Node<'_>| matches!(node.kind(), Kind::Paragraph | Kind::Heading);
            let replacement = match (kind, local) {
                (ChangeType::Deletion, b"change") if *direct => {
                    let restored = restore(change.declaration, parent)?;
                    if !restored.is_empty() {
                        spaces::empty_suffix(parent, &mut span);
                    }
                    if let Some((_, style, _)) = inherited
                        && !restored.is_empty()
                        && !restored.contains('<')
                    {
                        format!("{style}{restored}{}", end_tag(style))
                    } else {
                        restored
                    }
                },
                (ChangeType::Insertion | ChangeType::FormatChange, b"change-start") if *direct => {
                    open = Some((i, span, parent));
                    continue;
                },
                (kind, b"change-end") if kind != ChangeType::Deletion && *direct => {
                    let (_, mut start, first) = open.take().ok_or_else(unsupported)?;
                    let inner = &xml[start.end..span.start];
                    span.start = start.start;
                    if first.id() != parent.id() {
                        if kind != ChangeType::Insertion {
                            return Err(unsupported());
                        }
                        if paragraph(first)
                            && paragraph(parent)
                            && (first.parent().map(|p| p.id()) == parent.parent().map(|p| p.id())
                                || lists::siblings(first, parent))
                        {
                            // Without text before the range the paragraph at its end
                            // survives, including its style.
                            let end = start.end + inner.len();
                            let mut joined = "";
                            let reopened = self.reopen(body, start.start, parent.start_tag())?;
                            if !reopened && paragraph::blank_before(first, start.start)? {
                                start.start = first.range().start;
                                joined = parent.start_tag();
                            } else if !reopened
                                && xml::tag_name(first.start_tag())
                                    != xml::tag_name(parent.start_tag())
                            {
                                return Err(unsupported());
                            }
                            // Pictures anchored to the surviving paragraph precede
                            // its text, so the range covers them without owning them.
                            // An empty paragraph or changes inside a picture leave
                            // open what survives.
                            let anchored = paragraph::anchored(parent, end)?;
                            if !anchored.is_empty()
                                && xml[span.end..parent.content_range().end]
                                    .trim_ascii()
                                    .is_empty()
                                || anchored
                                    .iter()
                                    .any(|r| paragraph::has_changes(body, &xml[r.clone()]))
                            {
                                return Err(unsupported());
                            }
                            let mut at = start.start;
                            for anchored in anchored {
                                self.replace_revision(body, at..anchored.start, joined)?;
                                joined = "";
                                at = anchored.end;
                            }
                            self.replace_revision(body, at..span.end, joined)?;
                            continue;
                        } else if paragraph(first)
                            && paragraph(parent)
                            && first.parent().is_some_and(|p| p.kind() == Kind::Cell)
                            && parent.parent().is_some_and(|p| p.kind() == Kind::Cell)
                        {
                            // Writer retains the cells and removes only their selected text.
                            self.replace_revision(
                                body,
                                start.start..first.content_range().end,
                                "",
                            )?;
                            for n in first.id().0 + 1..parent.id().0 {
                                let node = body.node(NodeId(n)).ok_or_else(unsupported)?;
                                if paragraph(node) && !node.content_range().is_empty() {
                                    self.changed_input(node);
                                    self.replace_revision(body, node.content_range(), "")?;
                                }
                            }
                            span.start = parent.content_range().start;
                        } else if parent.parent().is_some_and(|p| p.id() == first.id())
                            && start.end + inner.len() == parent.content_range().start
                        {
                            self.replace_revision(body, span, parent.start_tag())?;
                            continue;
                        } else {
                            return Err(unsupported());
                        }
                    }
                    if kind == ChangeType::Insertion {
                        String::new()
                    } else {
                        let full = span == parent.content_range();
                        let reset = formatting::paragraph(self, parent, full)?;
                        let restored = unformat(parent, inner, change.declaration, reset)?;
                        if !reset && restored == inner && formatting::in_paragraph(parent) {
                            return Err(unsupported());
                        }
                        restored
                    }
                },
                _ => return Err(unsupported()),
            };
            self.replace_revision(body, span, &replacement)?;
        }
        if let Some(i) = open.map(|(i, _, _)| i).or_else(|| {
            selected
                .iter()
                .position(|v| v.as_ref().is_none_or(|c| !c.found))
        }) {
            *blocked = i;
            return Err(unsupported());
        }
        spaces::protect(self, body, first_marker)
    }
    /// A change mark belongs to the unchanged text beside the replacement. A
    /// longer prefix must move the mark, including the formatting inside it.
    pub(super) fn edit_adjacent(
        &mut self,
        target: Node<'_>,
        text: &str,
        kept: &[super::Kept],
    ) -> Result<bool> {
        let body = target.body();
        let Some(index) = &body.tree.revisions else {
            return Ok(false);
        };
        if !matches!(
            target.kind(),
            Kind::Paragraph | Kind::Heading | Kind::Span | Kind::Hyperlink
        ) {
            return Ok(false);
        }
        let range = target.content_range();
        let at = index
            .markers
            .partition_point(|(span, _, _)| span.end as usize <= range.start);
        // Use only boundaries recorded directly in this node. Other kept
        // objects or a mark in a nested span need the usual text renderer.
        let mut marks = index.markers[at..].iter();
        for item in kept {
            if !marks.next().is_some_and(|(span, parent, direct)| {
                *direct && *parent == target.id() && span.start as usize == item.range.start
            }) {
                return Ok(false);
            }
        }
        let old = target.text()?;
        if old == text {
            return Ok(true);
        }
        // Only replace the gap containing the edit. At a shared boundary
        // leave ends on the left and starts on the right.
        let same = old
            .chars()
            .zip(text.chars())
            .take_while(|(a, b)| a == b)
            .count();
        let mut gap = kept.partition_point(|m| m.offset < same);
        while let Some(mark) = kept.get(gap) {
            let tag = &body.content()[mark.range.clone()];
            if mark.offset != same
                || body
                    .prefixes()
                    .is(xml::tag_name(tag).as_bytes(), Ns::Text, "change-start")
            {
                break;
            }
            gap += 1;
        }
        let byte = |n| old.char_indices().nth(n).map_or(old.len(), |(i, _)| i);
        let (start, prefix) = kept[..gap]
            .last()
            .map_or((range.start, 0), |m| (m.range.end, byte(m.offset)));
        let (end, suffix) = kept
            .get(gap)
            .map_or((range.end, old.len()), |m| (m.range.start, byte(m.offset)));
        let Some(replacement) = text
            .strip_prefix(&old[..prefix])
            .and_then(|s| s.strip_suffix(&old[suffix..]))
        else {
            return Ok(false);
        };
        let range = start..end;
        let mut bytes = String::new();
        xml::encode_text(&mut bytes, body.prefixes(), replacement);
        self.replace_revision(body, range, &bytes)?;
        Ok(true)
    }
}
