//! The elements of a small pivot part, with decoded attributes and positions.

use crate::error::{Result, invalid, malformed};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{Reader, XmlVersion, events::Event};
use std::ops::Range;

pub(super) struct Element {
    /// The name without its prefix.
    pub name: Box<str>,
    pub attrs: Vec<(Box<str>, Box<str>)>,
    pub children: Vec<Element>,
    /// The bytes of the whole element.
    pub span: Range<usize>,
}

/// The length of the byte order mark, which the positions of a reader leave out.
pub(in crate::pivot) fn mark(xml: &[u8]) -> usize {
    if xml.starts_with(b"\xEF\xBB\xBF") {
        3
    } else {
        0
    }
}

impl Element {
    /// Read the one root element of a part.
    pub(super) fn parse(xml: &[u8]) -> Result<Self> {
        Self::read(xml, false)
    }

    /// Only materialize the extension list. Worksheet data and styles
    /// outside the list can be much larger than the controls themselves.
    pub(super) fn extensions(xml: &[u8]) -> Result<Self> {
        Self::read(xml, true)
    }

    #[inline(never)]
    fn read(xml: &[u8], extensions: bool) -> Result<Self> {
        let mut skip = 0;
        let mark = mark(xml);
        let mut reader = Reader::from_reader(&xml[mark..]);
        let mut open: Vec<Self> = Vec::new();
        loop {
            let start = mark + reader.buffer_position() as usize;
            let event = reader.read_event().map_err(malformed)?;
            let end = mark + reader.buffer_position() as usize;
            if extensions {
                match &event {
                    Event::DocType(_) | Event::PI(_) => {
                        return Err(invalid("DTDs and processing instructions are rejected"));
                    },
                    Event::Start(tag) | Event::Empty(tag)
                        if skip > 0
                            || (open.len() == 1 && tag.local_name().as_ref() != b"extLst") =>
                    {
                        skip += usize::from(matches!(event, Event::Start(_)));
                        if skip >= 256 {
                            return Err(invalid("worksheet markup is nested too deeply"));
                        }
                        continue;
                    },
                    Event::End(_) if skip > 0 => {
                        skip -= 1;
                        continue;
                    },
                    _ => {},
                }
            }
            let done = match event {
                Event::Start(ref tag) | Event::Empty(ref tag) => {
                    let mut attrs = Vec::new();
                    for attr in tag.checked_attributes() {
                        let attr = attr.map_err(malformed)?;
                        let value = attr
                            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                            .map_err(malformed)?;
                        attrs.push((
                            String::from_utf8_lossy(attr.key.as_ref()).into(),
                            value.into(),
                        ));
                    }
                    let element = Self {
                        name: String::from_utf8_lossy(tag.local_name().as_ref()).into(),
                        attrs,
                        children: Vec::new(),
                        span: start..end,
                    };
                    if matches!(event, Event::Start(_)) {
                        if open.len() > 64 {
                            return Err(invalid("pivot markup is nested too deeply"));
                        }
                        open.push(element);
                        continue;
                    }
                    element
                },
                Event::End(_) => {
                    let mut element = open.pop().ok_or_else(|| invalid("unbalanced markup"))?;
                    element.span.end = end;
                    element
                },
                Event::Eof => return Err(invalid("missing pivot markup")),
                _ => continue,
            };
            match open.last_mut() {
                Some(parent) => parent.children.push(done),
                None => return Ok(done),
            }
        }
    }

    #[inline(never)]
    pub(super) fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(key, _)| &**key == name)
            .map(|(_, value)| &**value)
    }

    #[inline(never)]
    pub(super) fn number(&self, name: &str) -> Option<u32> {
        self.attr(name)?.parse().ok()
    }

    #[inline(never)]
    pub(super) fn flag(&self, name: &str, default: bool) -> bool {
        self.attr(name)
            .map_or(default, |v| matches!(v, "1" | "true"))
    }

    #[inline(never)]
    pub(super) fn child(&self, name: &str) -> Option<&Self> {
        self.children.iter().find(|child| &*child.name == name)
    }

    /// The children of the child `name`.
    #[inline(never)]
    pub(super) fn list(&self, name: &str) -> &[Self] {
        self.child(name).map_or(&[], |child| &child.children)
    }

    /// The text of an attribute with the escapes of SpreadsheetML decoded.
    pub(super) fn text(&self, name: &str) -> Result<Option<String>> {
        self.attr(name)
            .map(crate::raw::strings::decode_spreadsheet_text)
            .transpose()
    }

    /// Visit this element and everything in it.
    pub(super) fn walk(&self, visit: &mut dyn FnMut(&Self)) {
        visit(self);
        for child in &self.children {
            child.walk(visit);
        }
    }
}
