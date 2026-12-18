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

/// Each byte selects a previously seen range length, gap and event kind.
/// Neither cell contents nor attribute values are shared across occurrences.
/// Fall back to the worksheet reader when either budget is exhausted.
pub(super) struct Tokens<'a> {
    xml: &'a str,
    indices: Vec<u8>,
    limit: usize,
    tokens: Vec<Token>,
    lookup: HashMap<Token, u8>,
    recent: [u8; 256],
    end: usize,
    root: Option<NamespaceResolver>,
}

impl<'a> Tokens<'a> {
    const BYTES_PER_EVENT: usize = 25;
    const MAX_INDICES: usize = 512 * 1024;

    pub(super) fn new(xml: &'a str) -> Option<Self> {
        // The XML buffer is already resident even for a sheet with no cells.
        // Bound the stream to 4% of those bytes and at most 512 KiB.
        let limit = (xml.len() / Self::BYTES_PER_EVENT).min(Self::MAX_INDICES);
        let mut indices = Vec::new();
        indices.try_reserve_exact(limit).ok()?;
        Some(Self {
            xml,
            indices,
            limit,
            tokens: Vec::new(),
            lookup: HashMap::new(),
            recent: [0; 256],
            end: 0,
            root: None,
        })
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
            // Only reuse the root resolver when no descendant can bind a
            // prefix. A match in text or a comment just disables replay.
            if xml[end..].contains("xmlns") {
                return None;
            }
            self.root = Some(resolver.clone());
        }
        let token = Token {
            gap: start.checked_sub(self.end)?.try_into().ok()?,
            len,
            kind,
        };
        // Stop early on dense runs of short tags rather than building most
        // of a stream that will not fit.
        if self.indices.len() == self.limit
            || (self.indices.len().is_multiple_of(1024)
                && self.indices.len() * Self::BYTES_PER_EVENT > end)
        {
            return None;
        }
        // Most cells repeat the same few tag lengths. Check the full
        // descriptor on a hit because different events can share a slot.
        let slot = usize::from(len) % 128 + if matches!(kind, Kind::End) { 128 } else { 0 };
        let cached = self.recent[slot];
        let index = if self.tokens.get(usize::from(cached)) == Some(&token) {
            cached
        } else if let Some(&index) = self.lookup.get(&token) {
            index
        } else {
            let index = u8::try_from(self.tokens.len()).ok()?;
            self.lookup.try_reserve(1).ok()?;
            self.tokens.try_reserve(1).ok()?;
            self.lookup.insert(token, index);
            self.tokens.push(token);
            index
        };
        self.recent[slot] = index;
        self.indices.push(index);
        self.end = end;
        Some(())
    }

    pub(super) fn project(self, decoder: Decoder) -> Result<Option<WorksheetHandler>> {
        let Some(resolver) = self.root else {
            return Ok(None);
        };
        let mut worksheet = WorksheetHandler::new();
        let mut end = 0;
        drop(self.lookup);
        for index in self.indices {
            let token = self.tokens[usize::from(index)];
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
    use super::{Event, NamespaceKind, Tokens};
    use litchi_odf_common::{ResolvedReader, XmlStreamLimits};

    #[test]
    fn column_runs_exhaust_the_byte_budget_without_growing_the_buffer() {
        let xml = format!("<root>{}</root>", "<column/>".repeat(1000));
        let mut tokens = Tokens::new(&xml).unwrap();
        let capacity = tokens.indices.capacity();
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
        assert_eq!(tokens.indices.capacity(), capacity);
        assert_eq!(tokens.indices.len(), xml.len() / Tokens::BYTES_PER_EVENT);
        assert_eq!(tokens.tokens.len(), 3);
    }
}
