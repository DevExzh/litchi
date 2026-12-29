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
    history: Option<Range<usize>>,
    section: bool,
}

fn unsupported() -> crate::Error {
    refusal("the paragraph boundary cannot carry a tracked insertion")
}

impl Properties {
    fn read(doc: &Snapshot, paragraph: Range<usize>) -> Result<Self> {
        let xml = doc.xml_bytes();
        let mut reader = NsReader::from_reader(xml);
        let origin = litchi_core::xml::ReaderOrigin::of(xml);
        let mut result = Self {
            paragraph,
            head: 0,
            properties: None,
            mark: None,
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

pub(super) fn insert(
    doc: &Snapshot,
    position: Position,
    attributes: &str,
    mark_id: i64,
    allocate: &mut dyn FnMut(Option<&(i64, String)>) -> Result<i64>,
    edits: &mut Edits,
) -> Result<()> {
    let xml = doc.xml_bytes();
    let ns = doc.word_namespace();
    let added = Properties::read(doc, doc.element_range(&paragraph_at(position))?)?;
    let marker = format!(r#"<w:ins {attributes} w:id="{mark_id}"/>"#);
    let tail = xml[added.paragraph.end..doc.body_content_end()]
        .iter()
        .all(u8::is_ascii_whitespace);
    let owner = if tail && position.get() != 0 {
        let previous = doc.element_range(&paragraph_at(Position::new(position.get() - 1)))?;
        if !xml[previous.end..added.paragraph.start]
            .iter()
            .all(u8::is_ascii_whitespace)
        {
            return Err(unsupported());
        }
        let old = Properties::read(doc, previous)?;
        if old.section || old.mark.is_some() || added.mark.is_some() {
            return Err(unsupported());
        }
        let prior = old.properties.as_ref().map(|r| &xml[r.clone()]);
        if prior != added.properties.as_ref().map(|r| &xml[r.clone()]) {
            if old.history.is_some()
                || xml[old.paragraph.start..old.head]
                    .windows(5)
                    .any(|t| t == b"xmlns")
            {
                return Err(unsupported());
            }
            let prior =
                std::str::from_utf8(prior.unwrap_or(b"<w:pPr/>")).map_err(|_| unsupported())?;
            let history_id = allocate(None)?;
            added.add(
                doc,
                format!(r#"<w:pPrChange {attributes} w:id="{history_id}">{prior}</w:pPrChange>"#),
                edits,
            )?;
        }
        old
    } else {
        added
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
