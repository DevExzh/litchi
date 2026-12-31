//! Header and footer cells contribute to the flat export but have their own edit paths.

use super::SmallVec;
use crate::model::provenance::TextProvenance;
use std::ops::Range;

type Buffer = SmallVec<[u8; 256]>;
pub(super) enum Destination<'a> {
    Header(&'a mut Cells, &'a mut Buffer, &'a mut bool),
    Note(&'a mut Vec<(u32, u16)>),
}

/// Cell ranges in the paragraph being decoded, before the section is known.
#[derive(Default)]
pub(super) struct Cells(Vec<(usize, Range<usize>)>);

impl Cells {
    pub(super) fn append(&mut self, index: usize, buffer: &mut Buffer, text: &str) {
        let start = buffer.len();
        buffer.extend_from_slice(text.as_bytes());
        if let Some((i, range)) = self.0.last_mut()
            && *i == index
            && range.end == start
        {
            range.end = buffer.len();
        } else {
            self.0.push((index, start..buffer.len()));
        }
    }

    pub(super) fn record(
        self,
        p: &mut TextProvenance,
        section: usize,
        story: usize,
        header: &crate::HeaderFooter<'_>,
    ) -> crate::Result<()> {
        let mut ranges = self.0.into_iter().peekable();
        let invalid =
            || crate::Error::ParserError("invalid header or footer cell boundary".to_owned());
        while let Some(&(i, _)) = ranges.peek() {
            let text = &header.paragraphs.get(i).ok_or_else(invalid)?.text;
            let mut editable = String::new();
            let mut start = 0;
            while let Some((_, range)) = ranges.next_if(|(j, _)| *j == i) {
                editable.push_str(text.get(start..range.start).ok_or_else(invalid)?);
                start = range.end;
            }
            editable.push_str(text.get(start..).ok_or_else(invalid)?);
            p.header_text.push(((section, story, i), editable));
        }
        Ok(())
    }
}
