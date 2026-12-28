//! Word saves a whole-paragraph move with a mark in the paragraph
//! properties, a range start inside the paragraph and an end just after it.

use super::{ChangeKind, Frame, Metadata, NamespaceKind, OpenRange, RawWrapper, Side, Span};

pub(super) fn marker(frames: &[Frame], ns: NamespaceKind, local: &[u8]) -> Option<(usize, Side)> {
    let side = match local {
        b"moveFrom" => Side::From,
        b"moveTo" => Side::To,
        _ => return None,
    };
    let [.., p, props, run] = frames else {
        return None;
    };
    (ns.is_word()
        && p.namespace.is_word()
        && p.local == b"p"
        && props.namespace.is_word()
        && props.local == b"pPr"
        && run.namespace.is_word()
        && run.local == b"rPr")
        .then_some((p.id, side))
}

/// WordprocessingML range endpoints and proofing marks do not separate paragraphs.
#[must_use]
pub fn is_paragraph_anchor(local: &[u8]) -> bool {
    local == b"proofErr" || crate::document::is_revision_range_marker(local)
}

#[derive(Default)]
pub(super) struct ParagraphMoves {
    mark: Option<(usize, Side, Span, Metadata)>,
    closed: Option<(usize, usize)>,
}

impl ParagraphMoves {
    // A range can claim its mark only until the next paragraph mark.
    // Check the pending one before replacing it, in document order.
    pub(super) fn check_pending(
        &self,
        wanted: &std::collections::HashSet<usize>,
    ) -> crate::Result<()> {
        if let Some((_, side, span, _)) = &self.mark
            && wanted.contains(&span.start)
        {
            return Err(super::invalid(match side {
                Side::From => "Paragraph Mark Move From has no matching move range",
                Side::To => "Paragraph Mark Move To has no matching move range",
            }));
        }
        Ok(())
    }

    pub(super) fn record(&mut self, owner: usize, side: Side, span: Span, metadata: Metadata) {
        self.mark = Some((owner, side, span, metadata));
    }

    pub(super) fn close(&mut self, frame: &Frame, end: usize) {
        if self.mark.as_ref().is_some_and(|mark| mark.0 == frame.id) {
            self.closed = Some((frame.id, end));
        }
    }

    // The end of a paragraph move may follow zero-width markers. Leave
    // the markers in the XML for the same join pass as an ordinary mark.
    pub(super) fn observe_gap(
        &mut self,
        source: &[u8],
        begin: usize,
        end: usize,
        ns: NamespaceKind,
        event: &quick_xml::events::Event<'_>,
    ) {
        use quick_xml::events::Event;
        let Some((_, position)) = &mut self.closed else {
            return;
        };
        let local = match event {
            Event::Start(e) | Event::Empty(e) => e.local_name(),
            Event::End(e) => e.local_name(),
            _ => return,
        };
        if ns.is_word()
            && is_paragraph_anchor(local.as_ref())
            && super::classify_range(local.as_ref(), ns).is_none()
            && source[*position..begin].iter().all(u8::is_ascii_whitespace)
        {
            *position = end;
        }
    }

    pub(super) fn take(
        &mut self,
        source: &[u8],
        begin: usize,
        open: &OpenRange,
    ) -> Option<RawWrapper> {
        let (paragraph, end) = self.closed.take()?;
        let (owner, side, span, metadata) = self.mark.take()?;
        if Some(paragraph) != open.parent_frame
            || owner != paragraph
            || side != open.side
            || !source[end..begin].iter().all(u8::is_ascii_whitespace)
        {
            return None;
        }
        Some(RawWrapper {
            side: Some(side),
            kind: ChangeKind::Move,
            metadata,
            start: span,
            end: None,
            whole: span,
            deleted_names: Vec::new(),
            namespace_declarations: Vec::new(),
            scope_attributes: Vec::new(),
            children: Vec::new(),
        })
    }
}
