//! Borrow worksheet tokens only after the package passes structural validation.

use crate::worksheet::codec::{NamespaceKind, WorksheetHandler};
use litchi_core::Result;
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesCData, BytesEnd, BytesRef, BytesStart, BytesText, Event};
use quick_xml::name::NamespaceResolver;

enum Kind {
    Start(u8, NamespaceKind),
    Empty(u8, NamespaceKind),
    End,
    Text,
    CData,
    Reference,
}

struct Token {
    gap: u8,
    len: u16,
    kind: Kind,
}

/// Store ranges into the immutable XML, releasing each block as cells are
/// built. If the ranges do not fit, use the ordinary worksheet reader.
pub(super) struct Tokens<'a> {
    xml: &'a str,
    blocks: Vec<Vec<Token>>,
    end: usize,
    root: Option<NamespaceResolver>,
}

impl<'a> Tokens<'a> {
    pub(super) fn new(xml: &'a str) -> Self {
        Self {
            xml,
            blocks: Vec::new(),
            end: 0,
            root: None,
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
        self.end = end;
        if self
            .blocks
            .last()
            .is_none_or(|block| block.len() == block.capacity())
        {
            // Keep even a stream of tiny tags within a fraction of the
            // source size. This is an optimization budget, never a refusal.
            const BLOCK: usize = 4096;
            let remaining = (xml.len() / 16).checked_sub(self.blocks.len() * BLOCK)?;
            if remaining == 0 {
                return None;
            }
            self.blocks.try_reserve(1).ok()?;
            let mut block = Vec::new();
            block.try_reserve_exact(remaining.min(BLOCK)).ok()?;
            self.blocks.push(block);
        }
        self.blocks.last_mut()?.push(token);
        Some(())
    }

    pub(super) fn project(self, decoder: Decoder) -> Result<Option<WorksheetHandler>> {
        let Some(resolver) = self.root else {
            return Ok(None);
        };
        let mut worksheet = WorksheetHandler::new();
        let mut end = 0;
        for block in self.blocks {
            for token in block {
                let start = end + usize::from(token.gap);
                end = start + usize::from(token.len);
                let raw = &self.xml[start..end];
                let other = NamespaceKind::Other;
                let (ns, event) = match token.kind {
                    Kind::Start(n, ns) => {
                        (ns, Event::Start(BytesStart::from_content(raw, n.into())))
                    },
                    Kind::Empty(n, ns) => {
                        (ns, Event::Empty(BytesStart::from_content(raw, n.into())))
                    },
                    Kind::End => (other, Event::End(BytesEnd::new(raw))),
                    Kind::Text => (other, Event::Text(BytesText::from_escaped(raw))),
                    Kind::CData => (other, Event::CData(BytesCData::new(raw))),
                    Kind::Reference => (other, Event::GeneralRef(BytesRef::new(raw))),
                };
                worksheet.on_event(ns, &event, &resolver, decoder)?;
            }
        }
        Ok(Some(worksheet))
    }
}
