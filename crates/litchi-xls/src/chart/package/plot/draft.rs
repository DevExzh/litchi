//! Changes to a copy of a chart substream.
use super::read::{body, byte};
use super::{Patch, Range, Result, refusal};
use crate::chart::wire::record;

/// A chart substream with the changes made so far. All offsets refer to the
/// original bytes, so that the order of the changes does not matter.
pub(super) struct Draft<'a> {
    pub(super) input: &'a [u8],
    data: Vec<u8>,
    /// Original offsets where later bytes moved, and how far.
    shifts: Vec<(usize, isize)>,
    /// A new record does not fit the format.
    oversized: bool,
}

impl<'a> Draft<'a> {
    pub(super) fn new(input: &'a [u8]) -> Self {
        Self {
            input,
            data: input.to_vec(),
            shifts: Vec::new(),
            oversized: false,
        }
    }

    /// Replace an original range that no other change overlaps.
    #[inline(never)]
    pub(super) fn replace(&mut self, start: usize, end: usize, bytes: &[u8]) {
        let mut at = start;
        for &(from, by) in &self.shifts {
            if from <= start {
                at = at.wrapping_add_signed(by);
            }
        }
        let tail = self.data.split_off(at);
        self.data.extend_from_slice(bytes);
        self.data.extend_from_slice(&tail[end - start..]);
        if bytes.len() != end - start {
            let by = bytes.len().wrapping_sub(end - start) as isize;
            self.shifts.push((end, by));
        }
    }

    /// Replace an original range by new records.
    #[inline(never)]
    pub(super) fn records(&mut self, start: usize, end: usize, items: &[(u16, &[u8])]) {
        let mut bytes = Vec::new();
        for &(kind, data) in items {
            match record(kind, data) {
                Ok(new) => bytes.extend_from_slice(&new),
                Err(_) => self.oversized = true,
            }
        }
        self.replace(start, end, &bytes);
    }

    /// Replace the text of a stream record. Its checksum is stored after `head`
    /// bytes, and is followed by the length of the text. Excel ignores the
    /// classic records while the checksum of an empty stream matches them, so
    /// that checksum is cleared.
    #[inline(never)]
    pub(super) fn stream(&mut self, r: &Range, head: usize, crc: u32, text: &str) {
        let mut data = body(self.input, r).to_vec();
        data.truncate(head);
        let crc = if text.is_empty() { 0 } else { crc };
        data.extend_from_slice(&crc.to_le_bytes());
        data.extend_from_slice(&(text.len() as u32).to_le_bytes());
        data.extend_from_slice(text.as_bytes());
        self.records(r.start, r.end, &[(r.kind, &data)]);
    }

    /// Overwrite bytes in place.
    pub(super) fn put(&mut self, at: usize, bytes: &[u8]) {
        self.replace(at, at + bytes.len(), bytes);
    }

    /// Set or clear the bits of `mask`.
    #[inline(never)]
    pub(super) fn flag(&mut self, at: usize, mask: u8, on: bool) {
        let old = byte(self.input, at);
        self.put(at, &[if on { old | mask } else { old & !mask }]);
    }

    /// The changed bytes as one replacement.
    #[inline(never)]
    pub(super) fn finish(self) -> Result<Patch> {
        if self.oversized {
            return Err(refusal("the chart text is too long for a BIFF record"));
        }
        let (old, new) = (self.input, &self.data);
        let same = |(a, b): &(&u8, &u8)| a == b;
        let start = old.iter().zip(new).take_while(same).count();
        let tail = old[start..].iter().rev().zip(new[start..].iter().rev());
        let tail = tail.take_while(same).count();
        Ok((
            start..old.len() - tail,
            new[start..new.len() - tail].to_vec(),
        ))
    }
}

#[cfg(test)]
mod tests {
    use super::Draft;

    #[test]
    fn changes_use_original_offsets_in_any_order() {
        let mut draft = Draft::new(b"abcdef");
        draft.replace(1, 2, b"XYZ");
        draft.put(4, b"E");
        draft.replace(3, 3, b"-");
        draft.replace(2, 3, b"");
        assert_eq!(draft.finish().unwrap(), (1..5, b"XYZ-dE".to_vec()));
        assert_eq!(Draft::new(b"abc").finish().unwrap(), (3..3, Vec::new()));
    }
}
