//! In a paragraph inserted before another block the new break follows its
//! text. At story end the final mark stays put and the new break precedes
//! the text. Rejecting that break joins onto the last paragraph, including
//! its formatting, so save the original formatting there when it differs.

use super::{Position, Result, Snapshot, paragraph_at};
use crate::format::docx::element::refusal;
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
use std::ops::Range;

mod deletion;
mod formatting;
pub(super) use deletion::delete;

type Edits = Vec<(Range<usize>, Vec<u8>)>;

struct Properties {
    paragraph: Range<usize>,
    head: usize,
    properties: Option<Range<usize>>,
    mark: Option<Range<usize>>,
    inserted: Option<Range<usize>>,
    history: Option<Range<usize>>,
    mark_history: Option<Range<usize>>,
    blocked: Option<&'static str>,
}

fn unsupported() -> crate::Error {
    refusal("the paragraph boundary cannot carry a tracked insertion")
}

impl Properties {
    fn read(doc: &Snapshot, reader: &mut NsReader<&[u8]>, paragraph: Range<usize>) -> Result<Self> {
        let xml = doc.xml_bytes();
        let origin = litchi_core::xml::ReaderOrigin::of(xml);
        let mut result = Self {
            paragraph,
            head: 0,
            properties: None,
            mark: None,
            inserted: None,
            history: None,
            mark_history: None,
            blocked: None,
        };
        let mut depth = 0;
        let mut in_mark = false;
        loop {
            let start = origin
                .offset(reader.buffer_position())
                .ok_or_else(unsupported)?;
            let event = reader.read_event().map_err(bad_xml)?;
            let end = origin
                .offset(reader.buffer_position())
                .ok_or_else(unsupported)?;
            if start < result.paragraph.start {
                continue;
            }
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(e) | Event::Empty(e) => {
                    let (ns, name) = reader.resolver().resolve_element(e.name());
                    let word = matches!(ns,ResolveResult::Bound(ns) if ns.as_ref()==doc.word_namespace().as_bytes());
                    if depth == 0 {
                        if !word || name.as_ref() != b"p" {
                            return Err(unsupported());
                        }
                        result.head = end;
                        if empty {
                            break;
                        }
                    } else if depth == 1 {
                        if !word || name.as_ref() != b"pPr" {
                            break;
                        }
                        result.properties = Some(start..end);
                        if empty {
                            break;
                        }
                    } else if word {
                        let child = match (depth, name.as_ref()) {
                            (2, b"rPr") => {
                                if result.mark.replace(start..end).is_some() {
                                    return Err(refusal(
                                        "the paragraph has multiple mark property sets. Insert before that paragraph",
                                    ));
                                }
                                in_mark = !empty;
                                None
                            },
                            (2, b"pPrChange") => Some(&mut result.history),
                            (2, b"sectPr") => {
                                result.blocked = Some(
                                    "the preceding paragraph owns a section break. Insert before that paragraph",
                                );
                                None
                            },
                            (3, b"rPrChange") if in_mark => Some(&mut result.mark_history),
                            (3, b"ins") if in_mark => Some(&mut result.inserted),
                            (3, b"ins" | b"numberingChange") => {
                                result.blocked = Some(
                                    "the preceding paragraph has a numbering revision. Review it before appending",
                                );
                                None
                            },
                            (3, b"del" | b"moveFrom" | b"moveTo") => {
                                result.blocked = Some(
                                    "the preceding paragraph mark has a pending deletion or move. Review it before appending",
                                );
                                None
                            },
                            _ => None,
                        };
                        if let Some(child) = child {
                            if !empty {
                                let span = reader.read_to_end(e.name()).map_err(bad_xml)?;
                                if name.as_ref() == b"ins" && span.start != span.end {
                                    return Err(unsupported());
                                }
                            }
                            let end = origin
                                .offset(reader.buffer_position())
                                .ok_or_else(unsupported)?;
                            if child.replace(start..end).is_some() {
                                return Err(unsupported());
                            }
                            continue;
                        }
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(_) => {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                    if depth == 1 {
                        result.properties.as_mut().ok_or_else(unsupported)?.end = end;
                        break;
                    }
                    if depth == 2
                        && std::mem::take(&mut in_mark)
                        && let Some(r) = &mut result.mark
                    {
                        r.end = end;
                    }
                },
                Event::Eof => return Err(unsupported()),
                _ => {},
            }
        }
        Ok(result)
    }

    fn add(&self, doc: &Snapshot, child: String, edits: &mut Edits) -> Result<()> {
        if let Some(pr) = &self.properties {
            append(
                doc.xml_bytes(),
                pr,
                child,
                self.history.as_ref().map(|r| r.start),
                edits,
            )
        } else {
            let ns = doc.word_namespace();
            append(
                doc.xml_bytes(),
                &(self.paragraph.start..self.head),
                format!(r#"<w:pPr xmlns:w="{ns}">{child}</w:pPr>"#),
                Some(self.head),
                edits,
            )
        }
    }
}

fn append(
    xml: &[u8],
    range: &Range<usize>,
    child: String,
    at: Option<usize>,
    edits: &mut Edits,
) -> Result<()> {
    if xml[range.clone()].ends_with(b"/>") {
        let name = xml[range.start + 1..range.end - 2]
            .split(u8::is_ascii_whitespace)
            .next()
            .ok_or_else(unsupported)?;
        let mut bytes = format!(">{child}</").into_bytes();
        bytes.extend_from_slice(name);
        bytes.push(b'>');
        edits.push((range.end - 2..range.end, bytes));
    } else {
        let at = match at {
            Some(i) => i,
            None => {
                range.start + memchr::memrchr(b'<', &xml[range.clone()]).ok_or_else(unsupported)?
            },
        };
        edits.push((at..at, child.into_bytes()));
    }
    Ok(())
}

pub(super) fn bad_xml(e: quick_xml::Error) -> crate::Error {
    litchi_docx::Error::Xml(e.to_string()).into()
}

pub(super) struct Break<'a> {
    pub id: i64,
    pub author: &'a str,
    pub has_run: bool,
}

pub(super) struct Cursor<'a> {
    doc: &'a Snapshot,
    reader: NsReader<&'a [u8]>,
    original: formatting::Original<'a>,
    pending: Option<(Properties, String)>,
    group_size: usize,
    same_author: bool,
    revisions: &'a [litchi_docx::revision::Revision],
}

impl<'a> Cursor<'a> {
    pub(super) fn new(
        doc: &'a Snapshot,
        inserts: &[(super::Metadata, super::Target)],
        revisions: &'a [litchi_docx::revision::Revision],
    ) -> Self {
        Self {
            doc,
            reader: NsReader::from_reader(doc.xml_bytes()),
            pending: None,
            original: Default::default(),
            group_size: inserts.len(),
            same_author: inserts.windows(2).all(|w| w[0].0.author == w[1].0.author),
            revisions,
        }
    }

    // The native position counts only direct Word runs. Resolving a stand-alone
    // paragraph fragment can miss a second prefix bound on the document.
    pub(super) fn run(
        &mut self,
        paragraph: Position,
        at: Position,
        same: Option<&str>,
    ) -> Result<(Range<usize>, Option<Range<usize>>)> {
        let range = self.doc.element_range(&paragraph_at(paragraph))?;
        let origin = litchi_core::xml::ReaderOrigin::of(self.doc.xml_bytes());
        let reader = &mut self.reader;
        let mut index = 0;
        let mut adjacent = None;
        loop {
            let start = origin
                .offset(reader.buffer_position())
                .ok_or_else(unsupported)?;
            let event = reader.read_event().map_err(bad_xml)?;
            if start <= range.start && !matches!(event, Event::Eof) {
                continue;
            }
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(e) | Event::Empty(e) => {
                    let (ns, name) = reader.resolver().resolve_element(e.name());
                    let run = name.as_ref() == b"r"
                        && matches!(ns, ResolveResult::Bound(ns) if ns.as_ref() == self.doc.word_namespace().as_bytes());
                    let header_end = origin
                        .offset(reader.buffer_position())
                        .ok_or_else(unsupported)?;
                    if !empty {
                        reader.read_to_end(e.name()).map_err(bad_xml)?;
                    }
                    if run && index == at.get() {
                        let end = origin
                            .offset(reader.buffer_position())
                            .ok_or_else(unsupported)?;
                        return Ok((
                            start..end,
                            adjacent.filter(|end: &Range<usize>| end.end == start),
                        ));
                    }
                    // Only extend a matching wrapper with exactly the bindings and
                    // attributes we wrote. Do not inherit another wrapper's scope.
                    if let Some(attributes) = same
                        && e.name().as_ref() == b"w:ins"
                        && !empty
                    {
                        let xml = self.doc.xml_bytes();
                        let head = &xml[start..header_end];
                        let end = origin
                            .offset(reader.buffer_position())
                            .ok_or_else(unsupported)?;
                        let prefix = format!(r#"<w:ins {attributes} w:id=""#);
                        if let Some(id) = head
                            .strip_prefix(prefix.as_bytes())
                            .and_then(|s| s.strip_suffix(b"\">"))
                            && id.iter().all(u8::is_ascii_digit)
                            && xml[..end].ends_with(b"</w:ins>")
                        {
                            adjacent = Some(end - 8..end);
                        }
                    }
                    index += usize::from(run);
                },
                Event::End(_) | Event::Eof => return Err(unsupported()),
                _ => {},
            }
        }
    }

    pub(super) fn insert(
        &mut self,
        position: Position,
        attributes: &str,
        change: Break<'_>,
        allocate: &mut dyn FnMut() -> Result<i64>,
        edits: &mut Edits,
    ) -> Result<()> {
        let doc = self.doc;
        let xml = doc.xml_bytes();
        let ns = doc.word_namespace();
        let range = doc.element_range(&paragraph_at(position))?;
        let tail = self.group_size > 1
            || (position.get() + 1 == doc.paragraph_count()
                && anchors(&xml[range.end..doc.body_content_end()])?);
        let mut source = None;
        if tail && position.get() != 0 && self.pending.is_none() {
            let previous = doc.element_range(&paragraph_at(Position::new(position.get() - 1)))?;
            if !xml[previous.end..range.start]
                .iter()
                .all(u8::is_ascii_whitespace)
            {
                return Err(refusal(
                    "another block or range boundary separates the last two paragraphs. Insert before the last body paragraph or after it but before the boundary",
                ));
            }
            let prior = Properties::read(doc, &mut self.reader, previous)?;
            // The append did not move the prefix. Match historical owners by
            // their physical offsets in the original revision inventory.
            let origin = litchi_core::xml::ReaderOrigin::of(xml);
            for range in [&prior.history, &prior.mark_history].into_iter().flatten() {
                if !self.revisions.iter().any(|record| {
                    record
                        .source_offset()
                        .and_then(|at| origin.offset(at as u64))
                        == Some(range.start)
                        && record.author() == Some(change.author)
                }) {
                    return Err(refusal(
                        "the preceding paragraph already has a formatting revision by another author. Review it first or insert before that paragraph",
                    ));
                }
            }
            self.original = formatting::Original::read(xml, &prior)?;
            source = Some(prior);
        }
        let added = Properties::read(doc, &mut self.reader, range)?;
        let mark_id = if change.has_run && !(tail && position.get() == 0) {
            allocate()?
        } else {
            change.id
        };
        let marker = format!(r#"<w:ins {attributes} w:id="{mark_id}"/>"#);
        let owner = if !tail {
            added
        } else {
            // A blank document has an implicit final paragraph. Its first
            // insertion can change the text and formatting, never the mark.
            let contents = self.original.changes(
                xml,
                &added,
                attributes,
                (!change.has_run && position.get() == 0).then_some(mark_id),
                allocate,
            )?;
            // The next break may share this new paragraph's pPr with
            // inherited mark formatting. Publish both in a single splice.
            let prior = self.pending.take();
            if position.get() + 1 == doc.paragraph_count() {
                if !contents.is_empty() {
                    added.add(doc, contents, edits)?;
                }
            } else {
                if !contents.is_empty()
                    && (!self.same_author
                        || contents.len()
                            > litchi_docx::document::raw::Limits::default().max_xml_bytes()
                                / self.group_size)
                {
                    return Err(unsupported());
                }
                self.pending = Some((added, contents));
            }
            if let Some((p, mut props)) = prior {
                let mut reader = quick_xml::Reader::from_reader(props.as_bytes());
                if matches!(reader.read_event().map_err(bad_xml)?, Event::Start(e) if e.local_name().as_ref()==b"rPr")
                {
                    let head = reader.buffer_position() as usize;
                    props.insert_str(head, &marker);
                } else {
                    props.insert_str(0, &format!(r#"<w:rPr xmlns:w="{ns}">{marker}</w:rPr>"#));
                }
                return p.add(doc, props, edits);
            }
            let Some(old) = source else { return Ok(()) };
            // A terminal insertion left by another producer has no break
            // to own. Only the new break can be reviewed at this position.
            if let Some(range) = old.inserted {
                edits.push((range, marker.into_bytes()));
                return Ok(());
            }
            old
        };
        owner.change_mark(doc, marker, edits)
    }
}

impl Properties {
    fn change_mark(&self, doc: &Snapshot, marker: String, edits: &mut Edits) -> Result<()> {
        let ns = doc.word_namespace();
        let xml = doc.xml_bytes();
        if let Some(r) = &self.mark {
            let mut reader = quick_xml::Reader::from_reader(&xml[r.clone()]);
            reader.read_event().map_err(bad_xml)?;
            append(
                xml,
                r,
                marker,
                Some(r.start + reader.buffer_position() as usize),
                edits,
            )
        } else {
            self.add(
                doc,
                format!(r#"<w:rPr xmlns:w="{ns}">{marker}</w:rPr>"#),
                edits,
            )
        }
    }
}

fn anchors(xml: &[u8]) -> Result<bool> {
    if xml.iter().all(u8::is_ascii_whitespace) {
        return Ok(true);
    }
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader.read_event().map_err(bad_xml)? {
            Event::Eof => return Ok(true),
            Event::Start(e) | Event::Empty(e)
                if !litchi_docx::revision::authoring::is_paragraph_anchor(
                    e.local_name().as_ref(),
                ) =>
            {
                return Ok(false);
            },
            _ => {},
        }
    }
}
