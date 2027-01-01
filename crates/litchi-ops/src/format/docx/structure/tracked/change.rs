//! Record the old and new fragments of a main-story setter. The ordinary
//! setter owns the formatting and the physical text slots.

use super::{
    Commit, Docx, DocxEditor, HashSet, Metadata, Reader, Result, Snapshot, WorkEdit,
    element::refusal, identifiers, main_part, mark::bad_xml,
};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::revision::RevisionType;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{Reader as XmlReader, events::Event, name::ResolveResult, reader::NsReader};
use std::ops::Range;

type Edits = Vec<(Range<usize>, Vec<u8>)>;

pub(in crate::format::docx) struct Writer<'a> {
    pub(super) attributes: String,
    namespace: &'a str,
    pub(super) allocate: &'a mut dyn FnMut() -> Result<i64>,
    own: HashSet<usize>,
    insertions: Vec<Range<usize>>,
    source: &'a [u8],
    breaks: Vec<usize>,
    content: HashSet<String>,
}

type Prepare<'a> = &'a mut dyn FnMut(&mut Writer<'_>, &Snapshot, &WorkEdit) -> Result<Edits>;

impl Metadata {
    pub(in crate::format::docx) fn change(
        &self,
        docx: &Docx,
        work: WorkEdit,
        budget: usize,
        count: usize,
        prepare: Prepare<'_>,
    ) -> Result<Commit> {
        let editor = match work {
            WorkEdit::Eager(e) => DocxEditor::Edit(e),
            WorkEdit::Source(e) => DocxEditor::Source(e),
        };
        docx.publish_main(editor, budget, count, true, |xml, limits, doc, work| {
            let reader = Reader::new(limits.revisions_value());
            let revisions = reader.main_xml(xml)?;
            let mut ids = identifiers(&revisions);
            let mut requested = self.id.as_ref();
            self.record(
                xml,
                doc.word_namespace(),
                limits,
                budget,
                &revisions,
                &mut || ids(requested.take()),
                &mut |writer| prepare(writer, doc, work),
            )
        })
        .map_err(|e| self.refusal(e))
    }
    pub(in crate::format::docx) fn record(
        &self,
        xml: &std::sync::Arc<Vec<u8>>,
        namespace: &str,
        limits: &litchi_docx::SemanticLimits,
        budget: usize,
        revisions: &[litchi_docx::revision::Revision],
        allocate: &mut dyn FnMut() -> Result<i64>,
        prepare: &mut dyn FnMut(&mut Writer<'_>) -> Result<Edits>,
    ) -> Result<std::sync::Arc<Vec<u8>>> {
        let origin = ReaderOrigin::of(xml);
        let mut writer = Writer {
            attributes: self.attributes_in(namespace),
            namespace,
            allocate,
            content: HashSet::new(),
            own: HashSet::new(),
            insertions: Vec::new(),
            source: xml,
            breaks: Vec::new(),
        };
        for revision in revisions {
            let Some(start) = revision
                .source_offset()
                .and_then(|at| origin.offset(at as u64))
            else {
                continue;
            };
            if revision.author() == Some(self.author.as_str()) {
                writer.own.insert(start);
            }
            if matches!(
                revision.revision_type(),
                RevisionType::ParagraphMarkInsert | RevisionType::ParagraphMarkDelete
            ) {
                writer.breaks.push(start);
            }
            if revision.revision_type() == RevisionType::Insert {
                let mut input = XmlReader::from_reader(&xml[start..]);
                if let Event::Start(tag) = input.read_event().map_err(bad_xml)? {
                    input.read_to_end(tag.name()).map_err(bad_xml)?;
                    writer
                        .insertions
                        .push(start..start + input.buffer_position() as usize);
                }
            }
        }
        let edits = prepare(&mut writer)?;
        if edits.is_empty() {
            return Ok(xml.clone());
        }
        check_deletions(xml, revisions, &edits)?;
        let after = main_part::splice(xml, edits, budget)?;
        super::deletion::check_content(&after, limits, &writer.content)?;
        Ok(after)
    }
}

pub(super) fn check_deletions(
    xml: &[u8],
    revisions: &[litchi_docx::revision::Revision],
    edits: &Edits,
) -> Result<()> {
    if revisions.iter().any(|r| {
        matches!(
            r.revision_type(),
            RevisionType::RowDelete | RevisionType::CellDelete
        )
    }) {
        let mut targets = edits.iter().map(|(r, _)| r.start).collect::<Vec<_>>();
        targets.sort_unstable();
        crate::format::docx::review::Grid::from_xml(xml)?.check_deletions(revisions, &targets)?;
    }
    Ok(())
}

// Direct children only. Keep all bytes outside the selected elements,
// including whitespace, namespace declarations and unmodelled attributes.
pub(super) fn children(
    namespace: &str,
    xml: &[u8],
    visit: &mut dyn FnMut(&[u8], Range<usize>) -> Result<()>,
) -> Result<()> {
    let mut reader = NsReader::from_reader(xml);
    let Event::Start(owner) = reader.read_event().map_err(bad_xml)? else {
        return Ok(());
    };
    // The physical owner is a Word element. Its inherited prefix may
    // be declared outside this fragment. A local declaration wins.
    let inherited = owner.name().prefix().map(|p| p.into_inner());
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(bad_xml)?;
        let paired = matches!(event, Event::Start(_));
        let tag = match event {
            Event::Start(e) | Event::Empty(e) => e,
            Event::End(_) | Event::Eof => return Ok(()),
            _ => continue,
        };
        let (ns, name) = reader.resolver().resolve_element(tag.name());
        let word = match ns {
            ResolveResult::Bound(uri) => uri.as_ref() == namespace.as_bytes(),
            ResolveResult::Unbound => {
                inherited.is_none()
                    && !tag
                        .checked_attributes()
                        .any(|a| a.is_ok_and(|a| a.key.as_ref() == b"xmlns"))
            },
            ResolveResult::Unknown(prefix) if Some(prefix.as_slice()) == inherited => true,
            ResolveResult::Unknown(_)
                if matches!(
                    name.as_ref(),
                    b"pPr" | b"rPr" | b"pPrChange" | b"rPrChange" | b"sectPr"
                ) =>
            {
                return Err(refusal(
                    "the property prefix differs from its owner's. Declare its namespace locally before tracking this edit",
                ));
            },
            ResolveResult::Unknown(_) => false,
        };
        if paired {
            reader.read_to_end(tag.name()).map_err(bad_xml)?;
        }
        visit(
            if word { name.as_ref() } else { b"" },
            start..reader.buffer_position() as usize,
        )?;
    }
}

pub(in crate::format::docx) fn word_attribute(
    xml: &[u8],
    start: usize,
    namespace: &str,
    key: &[u8],
) -> Result<Range<usize>> {
    let mut reader = NsReader::from_reader(&xml[start..]);
    let tag = match reader.read_event().map_err(bad_xml)? {
        Event::Empty(e) | Event::Start(e) => e,
        _ => return Err(refusal("the tracked property has no marker")),
    };
    let invalid = || refusal("check the tracked property with a missing or invalid Word attribute");
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| invalid())?;
        if attr.key.local_name().as_ref() != key {
            continue;
        }
        // Extension attributes can have the same local name as a Word attribute.
        let word = match reader.resolver().resolve_attribute(attr.key).0 {
            ResolveResult::Bound(uri) => uri.as_ref() == namespace.as_bytes(),
            ResolveResult::Unknown(prefix) => {
                tag.name()
                    .prefix()
                    .is_some_and(|p| p.into_inner() == prefix)
                    || litchi_ooxml_common::mce::InScopeNamespaces::at_offset(
                        xml,
                        start,
                        &Default::default(),
                    )
                    .map_err(litchi_docx::Error::from)?
                    .namespace(&prefix)
                        == Some(namespace.as_bytes())
            },
            ResolveResult::Unbound => false,
        };
        if word {
            let at = attr
                .value
                .as_ptr()
                .addr()
                .checked_sub(xml.as_ptr().addr())
                .filter(|&at| at >= start && at.saturating_add(attr.value.len()) <= xml.len())
                .ok_or_else(invalid)?;
            return Ok(at..at + attr.value.len());
        }
    }
    Err(invalid())
}

pub(super) fn head(xml: &[u8]) -> Result<usize> {
    let mut reader = XmlReader::from_reader(xml);
    reader.read_event().map_err(bad_xml)?;
    Ok(reader.buffer_position() as usize)
}

pub(super) fn property(namespace: &str, xml: &[u8], key: &[u8]) -> Result<Range<usize>> {
    let mut range = 0..0;
    children(namespace, xml, &mut |name, r| {
        if name == key {
            if !range.is_empty() {
                return Err(refusal(
                    "review duplicate property sets before tracking edits",
                ));
            }
            range = r;
        }
        Ok(())
    })?;
    Ok(range)
}

/// The run without the attributes that preserve space.
fn without_space(run: &[u8]) -> Vec<u8> {
    const SPACE: &[u8] = br#" xml:space="preserve""#;
    let mut out = Vec::with_capacity(run.len());
    let mut from = 0;
    for at in memchr::memmem::find_iter(run, SPACE) {
        // The same words between two tags are text.
        if memchr::memrchr2(b'<', b'>', &run[..at]).is_none_or(|tag| run[tag] == b'>') {
            continue;
        }
        out.extend_from_slice(&run[from..at]);
        from = at + SPACE.len();
    }
    out.extend_from_slice(&run[from..]);
    out
}

impl Writer<'_> {
    pub(super) fn wrapper(&mut self, kind: &str, bytes: &[u8], out: &mut Vec<u8>) -> Result<()> {
        let id = (self.allocate)()?;
        self.content.insert(id.to_string());
        out.extend_from_slice(format!(r#"<w:{kind} {} w:id="{id}">"#, self.attributes).as_bytes());
        out.extend_from_slice(bytes);
        out.extend_from_slice(format!("</w:{kind}>").as_bytes());
        Ok(())
    }

    pub(in crate::format::docx) fn run(
        &mut self,
        at: usize,
        old: &[u8],
        new: &[u8],
        out: &mut Vec<u8>,
    ) -> Result<()> {
        // The setter omits xml:space where the text does not need it. That is no
        // change, and marking it would touch one copy of a text box only.
        if old == new || without_space(old) == new {
            out.extend_from_slice(old);
            return Ok(());
        }
        let index = self.insertions.partition_point(|r| r.start < at);
        if index > 0 && self.insertions[index - 1].contains(&at) {
            if !self.own.contains(&self.insertions[index - 1].start) {
                return Err(refusal(
                    "review the other author's insertion before editing this run",
                ));
            }
            out.extend_from_slice(new);
            return Ok(());
        }
        let before = property(self.namespace, old, b"rPr")?;
        let after = property(self.namespace, new, b"rPr")?;
        let p = before.end.max(head(old)?);
        let q = after.end.max(head(new)?);
        if old[p..] == new[q..] {
            return self.format(at, old, new, (before, after), "rPr", out);
        }
        if !property(self.namespace, &old[before], b"rPrChange")?.is_empty() {
            return Err(refusal(
                "review the existing formatting revision before replacing this run",
            ));
        }
        // Keep the new run at the original address for subsequent sets.
        let deleted = self.deleted_run(old)?;
        if !new.is_empty() {
            self.wrapper("ins", new, out)?;
        }
        self.wrapper("del", &deleted, out)
    }

    pub(super) fn deleted_run(&self, old: &[u8]) -> Result<Vec<u8>> {
        let mut deleted = Vec::new();
        let mut cursor = 0;
        children(self.namespace, old, &mut |name, r| {
            match name {
                b"t" => {
                    let mut reader = XmlReader::from_reader(&old[r.clone()]);
                    let tag = match reader.read_event().map_err(bad_xml)? {
                        Event::Start(e) | Event::Empty(e) => e,
                        _ => return Err(refusal("the text run has no opening tag")),
                    };
                    let start = r.start + tag.name().as_ref().len();
                    deleted.extend_from_slice(&old[cursor..start]);
                    deleted.extend_from_slice(b"delText");
                    cursor = start + 1;
                    if !old[r.clone()].ends_with(b"/>") {
                        let end = r.start
                            + memchr::memrchr(b'<', &old[r])
                                .ok_or_else(|| refusal("the text has no closing tag"))?
                            + tag.name().as_ref().len()
                            + 1;
                        deleted.extend_from_slice(&old[cursor..end]);
                        deleted.extend_from_slice(b"delText");
                        cursor = end + 1;
                    }
                },
                b"rPr" | b"tab" | b"br" | b"cr" | b"sym" | b"softHyphen" | b"noBreakHyphen" => {},
                _ => {
                    return Err(refusal(
                        "the run contains a field, object or other non-text content. Use find to replace just its text",
                    ));
                },
            }
            Ok(())
        })?;
        deleted.extend_from_slice(&old[cursor..]);
        Ok(deleted)
    }
}

// Preserve the enclosing element, creating its property set only when
// the native setter cleared the last property.
pub(in crate::format::docx) fn insert(
    xml: &[u8],
    range: Range<usize>,
    replacement: &[u8],
    out: &mut Vec<u8>,
) -> Result<()> {
    if range.is_empty() {
        let head = head(xml)?;
        if head == 0 {
            return Err(refusal(
                "the property owner is missing. Set the paragraph mark separately",
            ));
        }
        if xml[..head].ends_with(b"/>") {
            let name = xml[1..head - 2]
                .split(u8::is_ascii_whitespace)
                .next()
                .unwrap_or_default();
            out.extend_from_slice(&xml[..head - 2]);
            out.push(b'>');
            out.extend_from_slice(replacement);
            out.extend_from_slice(b"</");
            out.extend_from_slice(name);
            out.push(b'>');
            return Ok(());
        }
        out.extend_from_slice(&xml[..head]);
        out.extend_from_slice(replacement);
        out.extend_from_slice(&xml[head..]);
    } else {
        out.extend_from_slice(&xml[..range.start]);
        out.extend_from_slice(replacement);
        out.extend_from_slice(&xml[range.end..]);
    }
    Ok(())
}

impl Writer<'_> {
    pub(super) fn format(
        &mut self,
        at: usize,
        old: &[u8],
        new: &[u8],
        (before, after): (Range<usize>, Range<usize>),
        kind: &str,
        out: &mut Vec<u8>,
    ) -> Result<()> {
        let previous = &old[before.clone()];
        let current = &new[after.clone()];
        if previous == current {
            out.extend_from_slice(new);
            return Ok(());
        }
        let mut prior = previous.to_vec();
        let mut props = current.to_vec();
        if kind == "pPr" {
            // The mark is a separate owner. Keep its history out of pPrChange.
            let mark = property(self.namespace, previous, b"rPr")?;
            let new_mark = property(self.namespace, current, b"rPr")?;
            if previous[mark.clone()] != current[new_mark.clone()] {
                props.clear();
                self.format(
                    at + before.start,
                    previous,
                    current,
                    (mark.clone(), new_mark.clone()),
                    "rPr",
                    &mut props,
                )?;
                let mut other = false;
                children(self.namespace, previous, &mut |n, _| {
                    other |= n != b"rPr";
                    Ok(())
                })?;
                children(self.namespace, current, &mut |n, _| {
                    other |= n != b"rPr";
                    Ok(())
                })?;
                if !other
                    || previous[..mark.start] == current[..new_mark.start]
                        && previous[mark.end..] == current[new_mark.end..]
                {
                    return insert(new, after, &props, out);
                }
            }
            for name in [b"sectPr".as_slice(), b"rPr"] {
                let r = property(self.namespace, previous, name)?;
                if r.end > prior.len() {
                    return Err(refusal("the paragraph properties are out of order"));
                }
                prior.drain(r);
            }
        }
        let change = format!("{kind}Change");
        let history = property(self.namespace, previous, change.as_bytes())?;
        if !history.is_empty() {
            if !self.own.contains(&(at + before.start + history.start))
                || previous[history]
                    != current[property(self.namespace, current, change.as_bytes())?]
            {
                return Err(refusal(
                    "review the existing formatting revision before changing these properties",
                ));
            }
            return insert(new, after, &props, out);
        }
        if prior.is_empty() {
            prior = format!("<w:{kind}/>").into_bytes();
        }
        let id = (self.allocate)()?;
        if kind == "rPr" && !self.breaks.is_empty() {
            // A pending paragraph break has a live marker and a historical
            // copy. Word gives each its own ID, even for the same author.
            let base = at + before.start;
            let lo = self.breaks.partition_point(|p| *p < base);
            let hi = self.breaks.partition_point(|p| *p < base + previous.len());
            for &offset in self.breaks[lo..hi].iter().rev() {
                let slot = word_attribute(self.source, offset, self.namespace, b"id")?;
                let range = slot.start - base..slot.end - base;
                prior.splice(range, (self.allocate)()?.to_string().bytes());
            }
        }
        let mut history = format!(r#"<w:{change} {} w:id="{id}">"#, self.attributes).into_bytes();
        history.extend_from_slice(&prior);
        history.extend_from_slice(format!("</w:{change}>").as_bytes());
        if props.is_empty() {
            props = format!(r#"<w:{kind} xmlns:w="{}"/>"#, self.namespace).into_bytes();
        }
        let mut bytes = Vec::new();
        if props.ends_with(b"/>") {
            insert(&props, 0..0, &history, &mut bytes)?;
        } else {
            let i = memchr::memrchr(b'<', &props)
                .ok_or_else(|| refusal("the property set is incomplete"))?;
            bytes.extend_from_slice(&props[..i]);
            bytes.extend_from_slice(&history);
            bytes.extend_from_slice(&props[i..]);
        }
        insert(new, after, &bytes, out)
    }

    pub(in crate::format::docx) fn paragraph(
        &mut self,
        at: usize,
        old: &[u8],
        new: &[u8],
    ) -> Result<Vec<u8>> {
        let before = property(self.namespace, old, b"pPr")?;
        let after = property(self.namespace, new, b"pPr")?;
        let mut formatted = Vec::new();
        self.format(
            at,
            old,
            new,
            (before.clone(), after.clone()),
            "pPr",
            &mut formatted,
        )?;
        if old[before.end.max(head(old)?)..] == new[after.end.max(head(new)?)..] {
            return Ok(formatted);
        }
        // The paragraph setter changes the direct text slots in place.
        // Check each boundary, including every non-run sibling, before
        // preserving a run as a deletion at that slot.
        let mut runs = Vec::new();
        children(self.namespace, old, &mut |name, r| {
            if name != b"pPr" {
                runs.push((name == b"r", r));
            }
            Ok(())
        })?;
        let mut runs = runs.into_iter();
        let mut cursor = 0;
        let mut out = Vec::new();
        let blocked = || {
            refusal(
                "the edit would change an inline wrapper. Use find for its text or select an individual run",
            )
        };
        children(self.namespace, &formatted, &mut |name, r| {
            if name == b"pPr" {
                return Ok(());
            }
            let Some((run, previous)) = runs.next() else {
                // With no editable text slot the native setter appends a
                // fresh run after the existing objects and range markers.
                if name != b"r" {
                    return Err(blocked());
                }
                out.extend_from_slice(&formatted[cursor..r.start]);
                self.wrapper("ins", &formatted[r.clone()], &mut out)?;
                cursor = r.end;
                return Ok(());
            };
            if old[previous.clone()] != formatted[r.clone()] {
                if !run || name != b"r" {
                    return Err(blocked());
                }
                out.extend_from_slice(&formatted[cursor..r.start]);
                self.run(
                    at + previous.start,
                    &old[previous],
                    &formatted[r.clone()],
                    &mut out,
                )?;
                cursor = r.end;
            }
            Ok(())
        })?;
        if runs.next().is_some() {
            return Err(blocked());
        }
        out.extend_from_slice(&formatted[cursor..]);
        Ok(out)
    }
}

impl Writer<'_> {
    pub(in crate::format::docx) fn replace(
        &mut self,
        story: &litchi_docx::document::substitute::Story,
        replacements: &[litchi_docx::document::substitute::Replacement],
        format: &mut dyn FnMut(&mut litchi_docx::properties::Run),
    ) -> Result<Edits> {
        let mut failed = None;
        let result = story.replacement_splices(replacements, format, &mut |at, old, new, out| {
            if let Err(error) = self.run(at, old, new, out) {
                failed = Some(error);
                return Err(litchi_docx::document::Error::Refused {
                    position: at,
                    reason: litchi_docx::document::Refusal::RevisionDependency,
                });
            }
            Ok(())
        });
        if let Some(error) = failed {
            return Err(error);
        }
        Ok(result?.collect())
    }
}

impl Metadata {
    pub(in crate::format::docx) fn find(
        &self,
        doc: &Docx,
        work: WorkEdit,
        budget: usize,
        count: usize,
        plans: Vec<(
            litchi_docx::document::substitute::Story,
            Vec<litchi_docx::document::substitute::Replacement>,
        )>,
        text_only: bool,
        format: &mut dyn FnMut(&mut litchi_docx::properties::Run),
    ) -> Result<Commit> {
        use crate::format::docx::review::stories::StoryEdit;
        let editor = match work {
            WorkEdit::Eager(e) => DocxEditor::Edit(e),
            WorkEdit::Source(e) => DocxEditor::Source(e),
        };
        doc.publish_stories(editor, budget, count, true, |main, limits, source, edit| {
            let mut updated = main.clone();
            let mut parts = Vec::new();
            let mut requested = self.id.as_ref();
            for (story, mut replacements) in plans {
                if text_only {
                    replacements.retain(|r| {
                        r.text() != Some(&story.paragraphs()[r.paragraph()].text()[r.range()])
                    });
                }
                if replacements.is_empty() {
                    continue;
                }
                let before = match story.part() {
                    None => main.clone(),
                    Some(name) => {
                        let WorkEdit::Eager(e) = edit else {
                            return Err(refusal("the story part is unavailable"));
                        };
                        e.part_payload(name)?
                            .ok_or_else(|| refusal("the story part is missing"))?
                    },
                };
                let revisions = Reader::new(limits.revisions_value()).main_xml(&before)?;
                let mut ids = identifiers(&revisions);
                let after = self.record(
                    &before,
                    source.word_namespace(),
                    limits,
                    budget,
                    &revisions,
                    &mut || ids(requested.take()),
                    &mut |writer| writer.replace(&story, &replacements, format),
                )?;
                if after != before {
                    if let Some(name) = story.part() {
                        let name = litchi_opc::PackURI::new(name.to_owned())
                            .map_err(litchi_docx::Error::Uri)?;
                        parts.push(StoryEdit {
                            name,
                            before,
                            after,
                        });
                    } else {
                        updated = after;
                    }
                }
            }
            Ok((updated, parts))
        })
        .map_err(|e| self.refusal(e))
    }
}

#[cfg(test)]
mod tests {
    use super::{children, property};

    #[test]
    fn foreign_text_and_properties_never_acquire_word_ownership() {
        let xml = br#"<w:r xmlns:x="urn:foreign"><x:rPr/><w:rPr/><x:t>private</x:t><w:t>ok</w:t><w:t xmlns:w="urn:foreign">private</w:t></w:r>"#;
        let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        assert_eq!(&xml[property(ns, xml, b"rPr").unwrap()], b"<w:rPr/>");
        let mut texts = Vec::new();
        children(ns, xml, &mut |name, span| {
            if name == b"t" {
                texts.push(&xml[span]);
            }
            Ok(())
        })
        .unwrap();
        assert_eq!(texts, [b"<w:t>ok</w:t>"]);
    }
}
