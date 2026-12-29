//! In a paragraph inserted before another block the new break follows its
//! text. At story end the final mark stays put and the new break precedes
//! the text. Rejecting that break joins onto the last paragraph, including
//! its formatting, so save the original formatting there when it differs.

use super::{Position, Result, Snapshot, paragraph_at};
use crate::format::docx::element::refusal;
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
use std::ops::Range;

type Edits = Vec<(Range<usize>, Vec<u8>)>;

struct Properties {
    paragraph: Range<usize>,
    head: usize,
    properties: Option<Range<usize>>,
    mark: Option<Range<usize>>,
    inserted: bool,
    history: Option<Range<usize>>,
    section: bool,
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
            inserted: false,
            history: None,
            section: false,
        };
        let mut depth = 0;
        loop {
            let start = origin
                .offset(reader.buffer_position())
                .ok_or_else(unsupported)?;
            let event = reader
                .read_event()
                .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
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
                    } else if word && depth == 2 {
                        match name.as_ref() {
                            b"rPr" => result.mark = Some(start..end),
                            b"pPrChange" => result.history = Some(start..end),
                            b"sectPr" => result.section = true,
                            _ => {},
                        }
                    }
                    if depth == 3 && word && name.as_ref() == b"ins" && result.mark.is_some() {
                        result.inserted = true;
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(e) => {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                    if depth == 1 {
                        result.properties.as_mut().ok_or_else(unsupported)?.end = end;
                        break;
                    }
                    if depth == 2 {
                        let range = match e.local_name().as_ref() {
                            b"rPr" => &mut result.mark,
                            b"pPrChange" => &mut result.history,
                            _ => continue,
                        };
                        if let Some(r) = range.as_mut().filter(|r| r.end > r.start) {
                            r.end = end;
                        }
                    }
                },
                Event::Eof => return Err(unsupported()),
                _ => {},
            }
        }
        Ok(result)
    }

    fn add(&self, doc: &Snapshot, child: String, edits: &mut Edits) -> Result<()> {
        let xml = doc.xml_bytes();
        let ns = doc.word_namespace();
        let (range, content) = if let Some(properties) = &self.properties {
            (properties.clone(), child)
        } else {
            (
                self.paragraph.start..self.head,
                format!(r#"<w:pPr xmlns:w="{ns}">{child}</w:pPr>"#),
            )
        };
        if xml[range.clone()].ends_with(b"/>") {
            let name = xml[range.start + 1..range.end - 2]
                .split(u8::is_ascii_whitespace)
                .next()
                .ok_or_else(unsupported)?;
            let mut bytes = format!(">{content}</").into_bytes();
            bytes.extend_from_slice(name);
            bytes.push(b'>');
            edits.push((range.end - 2..range.end, bytes));
        } else {
            let at = if let Some(history) = &self.history {
                history.start
            } else if self.properties.is_some() {
                range.start + memchr::memrchr(b'<', &xml[range]).ok_or_else(unsupported)?
            } else {
                self.head
            };
            edits.push((at..at, content.into_bytes()));
        }
        Ok(())
    }
}

pub(super) struct Cursor<'a> {
    doc: &'a Snapshot,
    reader: NsReader<&'a [u8]>,
    previous: Option<Properties>,
    grouped: bool,
    own_mark: bool,
}

impl<'a> Cursor<'a> {
    pub(super) fn new(doc: &'a Snapshot, grouped: bool) -> Self {
        Self {
            doc,
            reader: NsReader::from_reader(doc.xml_bytes()),
            previous: None,
            grouped,
            own_mark: false,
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
            let event = reader
                .read_event()
                .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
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
                        reader
                            .read_to_end(e.name())
                            .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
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
        mark_id: i64,
        allocate: &mut dyn FnMut() -> Result<i64>,
        edits: &mut Edits,
    ) -> Result<()> {
        let doc = self.doc;
        let xml = doc.xml_bytes();
        let ns = doc.word_namespace();
        let range = doc.element_range(&paragraph_at(position))?;
        let tail = self.grouped
            || xml
                .get(range.end..doc.body_content_end())
                .is_some_and(|gap| gap.iter().all(u8::is_ascii_whitespace));
        self.own_mark |= !tail || position.get() == 0;
        if !self.own_mark && self.previous.is_none() {
            let previous = doc.element_range(&paragraph_at(Position::new(position.get() - 1)))?;
            if !xml[previous.end..range.start]
                .iter()
                .all(u8::is_ascii_whitespace)
            {
                return Err(unsupported());
            }
            let old = Properties::read(doc, &mut self.reader, previous)?;
            self.own_mark = old.inserted;
            self.previous = Some(old);
        }
        let added = Properties::read(doc, &mut self.reader, range)?;
        let marker = format!(r#"<w:ins {attributes} w:id="{mark_id}"/>"#);
        let owner = if self.own_mark {
            added
        } else {
            let old = self.previous.take().ok_or_else(unsupported)?;
            if old.section || old.mark.is_some() || added.mark.is_some() {
                return Err(unsupported());
            }
            let prior = old.properties.as_ref().map(|r| &xml[r.clone()]);
            if prior != added.properties.as_ref().map(|r| &xml[r.clone()]) {
                if self.grouped
                    || old.history.is_some()
                    || xml[old.paragraph.start..old.head]
                        .windows(5)
                        .any(|t| t == b"xmlns")
                {
                    return Err(unsupported());
                }
                let prior =
                    std::str::from_utf8(prior.unwrap_or(b"<w:pPr/>")).map_err(|_| unsupported())?;
                let history_id = allocate()?;
                added.add(
                    doc,
                    format!(
                        r#"<w:pPrChange {attributes} w:id="{history_id}">{prior}</w:pPrChange>"#
                    ),
                    edits,
                )?;
            }
            self.previous = Some(added);
            old
        };
        if let Some(r) = owner.mark {
            let at = xml[r.clone()]
                .iter()
                .position(|&x| x == b'>')
                .ok_or_else(unsupported)?
                + r.start
                + 1;
            edits.push((at..at, marker.into_bytes()));
            Ok(())
        } else {
            owner.add(
                doc,
                format!(r#"<w:rPr xmlns:w="{ns}">{marker}</w:rPr>"#),
                edits,
            )
        }
    }
}
