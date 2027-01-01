//! A physical axis permutation shared by storage and formula coordinates.

use super::super::wire::{
    bytes_field, rebuild, repeated_bytes, single_bytes, single_varint, varint_field,
};
use super::{Error, Result, reserve};

/// A single move to a final index, or an exchange of two indices.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Reorder {
    /// Original position.
    pub from: u32,
    /// Final position.
    pub to: u32,
    /// Exchange the endpoints instead of shifting intervening indices.
    pub swap: bool,
}

impl Reorder {
    /// Destination of one original index.
    pub fn apply(self, index: u32) -> u32 {
        if index == self.from {
            self.to
        } else if self.swap {
            if index == self.to { self.from } else { index }
        } else if self.from < index && index <= self.to {
            index - 1
        } else if self.to <= index && index < self.from {
            index + 1
        } else {
            index
        }
    }

    /// The image of a closed range, if still contiguous. A move or swap
    /// inside the range leaves its bounds intact.
    pub fn interval(self, low: u32, high: u32) -> Option<(u32, u32)> {
        if high < low {
            return None;
        }
        let mut min = self.apply(low);
        let mut max = min;
        for i in [
            self.from,
            self.to,
            low.saturating_add(1),
            high.saturating_sub(1),
            high,
        ] {
            if (low..=high).contains(&i) {
                min = min.min(self.apply(i));
                max = max.max(self.apply(i));
            }
        }
        (max - min == high - low).then_some((min, max))
    }

    pub(super) fn stroke(self, run: &[u8], start: u32, end: u32) -> Result<Option<Vec<u8>>> {
        if self.interval(start, end - 1) == Some((start, end - 1)) {
            return Ok(None);
        }
        let mut output = Vec::new();
        let mut lo = start;
        let a = self.from.min(self.to);
        let b = self.from.max(self.to);
        for boundary in [a, a.saturating_add(1), b, b.saturating_add(1), end] {
            let hi = boundary.min(end);
            if hi <= lo {
                continue;
            }
            let part = rebuild(run, |inner| match inner.number {
                1 => varint_field(1, u64::from(self.apply(lo))).map(Some),
                2 => varint_field(2, u64::from(hi - lo)).map(Some),
                _ => Ok(None),
            })?;
            super::super::wire::push_bytes_field(&mut output, 2, &part)?;
            lo = hi;
        }
        Ok(Some(output))
    }

    fn arrange<T>(self, items: &mut [T]) -> Result<()> {
        let (from, to) = (self.from as usize, self.to as usize);
        if from.max(to) >= items.len() {
            return Err(Error::Unsupported);
        }
        if self.swap {
            items.swap(from, to);
        } else if from < to {
            items[from..=to].rotate_left(1);
        } else if from > to {
            items[to..=from].rotate_right(1);
        }
        Ok(())
    }

    pub(super) fn uids(self, axis: &mut super::UidAxis) -> Result<()> {
        self.arrange(&mut axis.uid_for_index)?;
        for value in &mut axis.index_for_uid {
            *value = u64::from(self.apply(u32::try_from(*value).map_err(|_| Error::Invalid)?));
        }
        Ok(())
    }

    pub(super) fn columns(self, row: &[u8], columns: u32) -> Result<Option<Vec<u8>>> {
        let wide = single_varint(row, 8)?.unwrap_or(0) != 0;
        let mut output = None;
        for (data, offsets, unit) in [(6, 7, if wide { 4 } else { 1 }), (3, 4, 1)] {
            let bytes = single_bytes(row, data)?.unwrap_or_default();
            let table = single_bytes(row, offsets)?.unwrap_or_default();
            if bytes.is_empty() && table.is_empty() {
                continue;
            }
            let mut cells = super::slots(bytes, table, unit)?;
            if cells.iter().skip(columns as usize).any(Option::is_some)
                || (!bytes.is_empty() && cells.iter().all(Option::is_none))
            {
                return Err(Error::Unsupported);
            }
            let last = self.from.max(self.to) as usize;
            if last >= columns as usize {
                return Err(Error::Invalid);
            }
            let capacity = cells.len();
            if last >= capacity {
                if self.from.min(self.to) as usize >= capacity {
                    continue;
                }
                let extra = last + 1 - capacity;
                reserve(&mut cells, extra)?;
                cells.resize(last + 1, None);
            }
            self.arrange(&mut cells)?;
            while cells.len() > capacity && cells.last() == Some(&None) {
                cells.pop();
            }
            let (moved, new_offsets) = super::encode_slots(bytes, cells, unit)?;
            if moved != bytes || new_offsets != table {
                output = Some(rebuild(
                    output.as_deref().unwrap_or(row),
                    |field| match field.number {
                        n if n == data => bytes_field(n, &moved).map(Some),
                        n if n == offsets => bytes_field(n, &new_offsets).map(Some),
                        _ => Ok(None),
                    },
                )?);
            }
        }
        Ok(output)
    }
}

// Native headers, tile rows and stroke runs are sparse, in index order.
// Sort the packed index and record ordinal to restore that
// order without allocating an array the size of a sparse table.
pub(super) fn ordered(data: Vec<u8>, number: u32, edit: super::AxisEdit) -> Result<Vec<u8>> {
    let super::AxisEdit::Reorder(_) = edit else {
        return Ok(data);
    };
    let records = repeated_bytes(&data, number)?;
    let mut indices = Vec::new();
    reserve(&mut indices, records.len())?;
    for (i, record) in records.iter().enumerate() {
        let index = u32::try_from(single_varint(record, 1)?.ok_or(Error::Invalid)?)
            .map_err(|_| Error::Invalid)?;
        indices.push((u64::from(index) << 32) | i as u64);
    }
    if indices.is_sorted() {
        return Ok(data);
    }
    indices.sort_unstable();
    let mut next = indices.into_iter();
    rebuild(&data, |field| {
        if field.number != number {
            return Ok(None);
        }
        bytes_field(
            number,
            records[next.next().ok_or(Error::Invalid)? as u32 as usize],
        )
        .map(Some)
    })
}
