//! Borrow worksheet tokens only after the package passes structural validation.

use crate::worksheet::codec::{NamespaceKind, WorksheetHandler};
use litchi_core::Result;
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesCData, BytesEnd, BytesRef, BytesStart, BytesText, Event};
use quick_xml::name::NamespaceResolver;
use std::collections::HashMap;

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum Kind {
    Start(u8, NamespaceKind),
    Empty(u8, NamespaceKind),
    End,
    Text,
    CData,
    Reference,
}

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
struct Token {
    gap: u8,
    len: u16,
    kind: Kind,
}

impl Token {
    /// Escape byte, tag and name length, gap, then the length in little-endian order.
    const ESCAPED_BYTES: usize = 6;

    fn encode(self) -> [u8; Self::ESCAPED_BYTES] {
        let namespace = |ns| match ns {
            NamespaceKind::Office => 0,
            NamespaceKind::Table => 1,
            NamespaceKind::Text => 2,
            NamespaceKind::Other => 3,
        };
        let (tag, name) = match self.kind {
            Kind::Start(name, ns) => (namespace(ns), name),
            Kind::Empty(name, ns) => (4 + namespace(ns), name),
            Kind::End => (8, 0),
            Kind::Text => (9, 0),
            Kind::CData => (10, 0),
            Kind::Reference => (11, 0),
        };
        let [low, high] = self.len.to_le_bytes();
        [ESCAPE, tag, name, self.gap, low, high]
    }

    fn decode(bytes: [u8; Self::ESCAPED_BYTES - 1]) -> Option<Self> {
        let [tag, name, gap, low, high] = bytes;
        let namespace = match tag % 4 {
            0 => NamespaceKind::Office,
            1 => NamespaceKind::Table,
            2 => NamespaceKind::Text,
            _ => NamespaceKind::Other,
        };
        let kind = match tag {
            0..4 => Kind::Start(name, namespace),
            4..8 => Kind::Empty(name, namespace),
            8 => Kind::End,
            9 => Kind::Text,
            10 => Kind::CData,
            11 => Kind::Reference,
            _ => return None,
        };
        Some(Self {
            gap,
            len: u16::from_le_bytes([low, high]),
            kind,
        })
    }
}

/// Marks a descriptor stored inline because the table of 255 is full.
const ESCAPE: u8 = u8::MAX;

/// Each byte selects a previously seen range length, gap and event kind.
/// Neither cell contents nor attribute values are shared across occurrences.
/// Descriptors beyond the first 255 are written inline after an escape byte,
/// so they share the byte budget rather than ending the recording. When the
/// budget is exhausted, the caller validates the rest of the document,
/// replays the recorded prefix and reads the remaining events directly.
pub(super) struct Tokens<'a> {
    xml: &'a str,
    indices: Vec<u8>,
    limit: usize,
    tokens: Vec<Token>,
    lookup: HashMap<Token, u8>,
    recent: [u8; 256],
    end: usize,
    next_check: usize,
    root: Option<NamespaceResolver>,
    root_end: usize,
}

impl<'a> Tokens<'a> {
    const BYTES_PER_EVENT: usize = 25;
    const MAX_INDICES: usize = 512 * 1024;

    pub(super) fn new(xml: &'a str) -> Self {
        // The XML buffer is already resident even for a sheet with no cells.
        // Bound the stream to 4% of those bytes and at most 512 KiB.
        // Grow on demand: an early admission then frees only a small block,
        // which leaves the allocator's large-block policy as it was.
        let limit = (xml.len() / Self::BYTES_PER_EVENT).min(Self::MAX_INDICES);
        Self {
            xml,
            indices: Vec::new(),
            limit,
            tokens: Vec::new(),
            lookup: HashMap::new(),
            recent: [0; 256],
            end: 0,
            next_check: 0,
            root: None,
            root_end: 0,
        }
    }

    pub(super) fn record(
        &mut self,
        resolver: &NamespaceResolver,
        namespace: NamespaceKind,
        event: &Event<'_>,
    ) -> Option<()> {
        let kind = match event {
            Event::Start(tag) => Kind::Start(tag.name().as_ref().len().try_into().ok()?, namespace),
            Event::Empty(tag) => Kind::Empty(tag.name().as_ref().len().try_into().ok()?, namespace),
            Event::End(_) => Kind::End,
            Event::Text(_) => Kind::Text,
            Event::CData(_) => Kind::CData,
            Event::GeneralRef(_) => Kind::Reference,
            // The worksheet handler ignores all other events.
            _ => return Some(()),
        };
        let xml = self.xml;
        let raw: &[u8] = event;
        let start = raw.as_ptr().addr().checked_sub(xml.as_ptr().addr())?;
        let end = start.checked_add(raw.len())?;
        // Use only exact, UTF-8-aligned slices returned by the source reader.
        xml.get(start..end)?;
        let len = raw.len().try_into().ok()?;
        if self.root.is_none() && matches!(kind, Kind::Start(..)) {
            // Replay reuses the root resolver. [`Tokens::project`] checks
            // that no recorded descendant can bind a prefix.
            self.root = Some(resolver.clone());
            self.root_end = end;
        }
        let token = Token {
            gap: start.checked_sub(self.end)?.try_into().ok()?,
            len,
            kind,
        };
        // Stop early on dense runs of short tags rather than building most
        // of a stream that will not fit.
        let used = self.indices.len();
        if used >= self.next_check {
            self.next_check = (used / 1024 + 1) * 1024;
            if used * Self::BYTES_PER_EVENT > end {
                return None;
            }
        }
        // Most cells repeat the same few tag lengths. Check the full
        // descriptor on a hit because different events can share a slot.
        let slot = usize::from(len) % 128 + if matches!(kind, Kind::End) { 128 } else { 0 };
        let cached = self.recent[slot];
        let index = if self.tokens.get(usize::from(cached)) == Some(&token) {
            Some(cached)
        } else if let Some(&index) = self.lookup.get(&token) {
            Some(index)
        } else if let Ok(index) = u8::try_from(self.tokens.len())
            && index != ESCAPE
        {
            self.lookup.try_reserve(1).ok()?;
            self.tokens.try_reserve(1).ok()?;
            self.lookup.insert(token, index);
            self.tokens.push(token);
            Some(index)
        } else {
            None
        };
        let width = index.map_or(Token::ESCAPED_BYTES, |_| 1);
        if used + width > self.limit {
            return None;
        }
        if self.indices.capacity() - used < width {
            let target = (self.indices.capacity() * 2).max(4096).min(self.limit);
            self.indices.try_reserve_exact(target - used).ok()?;
        }
        match index {
            Some(index) => {
                self.recent[slot] = index;
                self.indices.push(index);
            },
            None => self.indices.extend_from_slice(&token.encode()),
        }
        self.end = end;
        Some(())
    }

    /// Only reuse the root resolver when no recorded descendant can bind a
    /// prefix. A match in text or a comment just declines the replay.
    pub(super) fn replayable(&self) -> bool {
        self.root.is_some()
            && self
                .xml
                .get(self.root_end..self.end)
                .is_some_and(|recorded| !recorded.contains("xmlns"))
    }

    pub(super) fn project(self, decoder: Decoder) -> Result<Option<WorksheetHandler>> {
        if !self.replayable() {
            return Ok(None);
        }
        let Some(resolver) = self.root else {
            return Ok(None);
        };
        let mut worksheet = WorksheetHandler::new();
        let mut end = 0;
        drop(self.lookup);
        let mut stream = self.indices.as_slice();
        while let Some((&index, rest)) = stream.split_first() {
            stream = rest;
            let token = if index == ESCAPE {
                let Some((&bytes, rest)) = stream.split_first_chunk() else {
                    return Ok(None);
                };
                stream = rest;
                let Some(token) = Token::decode(bytes) else {
                    return Ok(None);
                };
                token
            } else {
                self.tokens[usize::from(index)]
            };
            let start = end + usize::from(token.gap);
            end = start + usize::from(token.len);
            let raw = &self.xml[start..end];
            let other = NamespaceKind::Other;
            let (ns, event) = match token.kind {
                Kind::Start(n, ns) => (ns, Event::Start(BytesStart::from_content(raw, n.into()))),
                Kind::Empty(n, ns) => (ns, Event::Empty(BytesStart::from_content(raw, n.into()))),
                Kind::End => (other, Event::End(BytesEnd::new(raw))),
                Kind::Text => (other, Event::Text(BytesText::from_escaped(raw))),
                Kind::CData => (other, Event::CData(BytesCData::new(raw))),
                Kind::Reference => (other, Event::GeneralRef(BytesRef::new(raw))),
            };
            worksheet.on_event(ns, &event, &resolver, decoder)?;
        }
        Ok(Some(worksheet))
    }
}

#[cfg(test)]
mod tests {
    use super::{ESCAPE, Event, NamespaceKind, Tokens};
    use crate::worksheet::codec::{WorksheetHandler, namespace_kind};
    use litchi_odf_common::{ResolvedReader, XmlStreamLimits};

    #[test]
    fn column_runs_exhaust_the_byte_budget_without_exceeding_it() {
        let xml = format!("<root>{}</root>", "<column/>".repeat(1000));
        let mut tokens = Tokens::new(&xml);
        let mut reader =
            ResolvedReader::from_xml(&xml, XmlStreamLimits::owner_default_value()).unwrap();
        loop {
            let event = reader.read_event().unwrap();
            assert!(!matches!(event, Event::Eof));
            if tokens
                .record(reader.resolver(), NamespaceKind::Other, &event)
                .is_none()
            {
                break;
            }
        }
        assert!(tokens.indices.capacity() <= tokens.limit);
        assert_eq!(tokens.indices.len(), xml.len() / Tokens::BYTES_PER_EVENT);
        assert_eq!(tokens.tokens.len(), 3);
    }

    #[test]
    fn descriptors_beyond_the_table_are_escaped_inline() {
        let cells: String = (1..=300)
            .map(|n| format!("<t:table-cell><p:p>{}</p:p></t:table-cell>", "a".repeat(n)))
            .collect();
        let xml = format!(
            r#"<o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:p="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><o:body><o:spreadsheet><t:table t:name="S"><t:table-row>{cells}</t:table-row></t:table></o:spreadsheet></o:body></o:document-content>"#
        );
        let mut tokens = Tokens::new(&xml);
        let mut direct = WorksheetHandler::new();
        let mut reader =
            ResolvedReader::from_xml(&xml, XmlStreamLimits::owner_default_value()).unwrap();
        loop {
            let (namespace, event) = reader.read_resolved_event().unwrap();
            let kind = namespace_kind(&namespace);
            if matches!(event, Event::Eof) {
                break;
            }
            assert!(tokens.record(reader.resolver(), kind, &event).is_some());
            direct
                .on_event(kind, &event, reader.resolver(), reader.decoder())
                .unwrap();
        }
        assert_eq!(tokens.tokens.len(), 255);
        assert!(tokens.indices.contains(&ESCAPE));
        let replayed = tokens.project(reader.decoder()).unwrap().unwrap();
        assert_eq!(replayed.finish().unwrap().0, direct.finish().unwrap().0);
    }
}
