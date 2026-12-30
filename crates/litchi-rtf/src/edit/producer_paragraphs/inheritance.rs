//! A paragraph reset does not reset the font. Empty marks and table cells
//! may therefore inherit root character controls that run readback cannot see.

use super::{ControlWord, Error, Reset, Segments, part};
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

        // A later \pard after \sect can mask the spacing of the text
        // before the break when the reader reports one paragraph for both.
        if !full_replay
            && let Some(&section) = self
                .sections
                .get(self.sections.partition_point(|&s| s < block.start))
            && section < block.end
            && !self
                .controls
                .get(end..before(section))
                .unwrap_or_default()
                .iter()
                .any(|(_, k)| *k == Reset::Paragraph)
        {
            return super::replay(bytes, self, block.start, out);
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

        restore(bytes, &self.controls, actual, end, full_replay, out);
        Ok(())
    }
}

impl Reset {
    pub(super) fn of(control: &ControlWord<'_>) -> Self {
        match control {
            ControlWord::Pard => Self::Paragraph,
            ControlWord::Plain => Self::Character,
            ControlWord::InsertRsid(_)
            | ControlWord::CharStyleRsid(_)
            | ControlWord::UnicodeSkip(_) => Self::None,
            _ if control.is_character_formatting() => Self::CharacterProperty,
            _ => Self::None,
        }
    }
}

// The row editor already walks the root controls up to each removed row.
#[derive(Default)]
pub(in crate::edit) struct RowCharacters(Vec<(Range<usize>, Reset)>);

impl RowCharacters {
    pub(in crate::edit) fn record(&mut self, control: &ControlWord<'_>, span: &Range<usize>) {
        let kind = Reset::of(control);
        if matches!(kind, Reset::Character | Reset::CharacterProperty) {
            self.0.push((span.clone(), kind));
        }
    }

    pub(in crate::edit) fn after_removal(&self, bytes: &[u8], row: Range<usize>) -> Vec<u8> {
        let mut out = Vec::new();
        let tail = bytes.get(row.end..).unwrap_or_default().trim_ascii_start();
        let next = tail
            .strip_prefix(br"\pard")
            .unwrap_or(tail)
            .trim_ascii_start();
        if !next.starts_with(br"\plain") && !next.starts_with(b"}") {
            let at = self.0.partition_point(|(span, _)| span.start < row.start);
            restore(bytes, &self.0, at, self.0.len(), false, &mut out);
        }
        out
    }
}

fn restore(
    bytes: &[u8],
    controls: &[(Range<usize>, Reset)],
    actual: usize,
    end: usize,
    full_replay: bool,
    out: &mut Vec<u8>,
) {
    let properties = |start, end| {
        controls
            .get(start..end)
            .unwrap_or_default()
            .iter()
            .filter(|(_, kind)| *kind == Reset::CharacterProperty)
            .map(|(span, _)| bytes.get(span.clone()).unwrap_or_default().trim_ascii_end())
    };
    let since_reset = |start, end| {
        controls
            .get(start..end)
            .unwrap_or_default()
            .iter()
            .rposition(|(_, kind)| *kind == Reset::Character)
            .map(|i| start + i + 1)
    };
    // Without a reset the removed controls themselves are sufficient.
    // Never copy the accumulated history into each row of a large removal.
    let start = if actual <= end && since_reset(actual, end).is_none() {
        actual
    } else {
        let wanted = since_reset(0, end).unwrap_or(0);
        let previous = since_reset(0, actual).unwrap_or(0);
        if properties(previous, actual).eq(properties(wanted, end)) {
            return;
        }
        out.extend_from_slice(br"\plain ");
        wanted
    };
    if !full_replay {
        for raw in properties(start, end) {
            out.extend_from_slice(raw);
            out.push(b' ');
        }
    }
}
