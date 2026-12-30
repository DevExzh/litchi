//! A paragraph reset does not reset the font. Empty marks and table cells
//! may therefore inherit root character controls that run readback cannot see.

use super::{Error, Reset, Segments, part};
use std::ops::Range;

impl Segments {
    pub(super) fn inherit(
        &self,
        bytes: &[u8],
        from: usize,
        block: &Range<usize>,
        full_replay: bool,
        out: &mut Vec<u8>,
    ) -> Result<(), Error> {
        let before = |at| self.controls.partition_point(|(span, _)| span.end <= at);
        let end = before(block.start);
        let actual = before(from);
        if end == actual {
            return Ok(());
        }

        // Only a root \plain before any content can protect the entire
        // block. A reset in a later cell does not protect the first cell.
        let mut at = block.start;
        for (span, reset) in self.controls.get(end..).unwrap_or_default() {
            if span.start >= block.end || !part(bytes, at..span.start)?.trim_ascii().is_empty() {
                break;
            }
            if *reset == Reset::Character {
                return Ok(());
            }
            at = span.end;
        }

        let state = |n| {
            let prefix = self.controls.get(..n).unwrap_or_default();
            let reset = prefix
                .iter()
                .rposition(|(_, kind)| *kind == Reset::Character);
            let properties = prefix.get(reset.map_or(0, |i| i + 1)..).unwrap_or_default();
            properties
                .iter()
                .filter(|(_, kind)| *kind == Reset::CharacterProperty)
                .map(|(span, _)| bytes.get(span.clone()).unwrap_or_default().trim_ascii_end())
        };
        if !state(actual).eq(state(end)) {
            out.extend_from_slice(br"\plain ");
            if !full_replay {
                for raw in state(end) {
                    out.extend_from_slice(raw);
                    out.push(b' ');
                }
            }
        }
        Ok(())
    }
}
