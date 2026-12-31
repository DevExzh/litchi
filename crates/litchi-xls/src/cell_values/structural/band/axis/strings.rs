//! Removing only cached String records leaves every row and cell in place.
//! Translate the byte positions in the sheet catalog, INDEX, DBCELL and
//! the edit inventory through the same list of omitted spans.

use super::{BOUND_SHEET, Caches, DBCELL, INDEX, ROW, Records, Snapshot};
use crate::cell_values::SheetData;
use std::sync::Arc;

impl Caches {
    pub(in crate::cell_values) fn has_strings(&self) -> bool {
        !self.strings.is_empty()
    }

    pub(in crate::cell_values) fn compact(
        &self,
        snapshot: &Snapshot,
        workbook: &mut Vec<u8>,
        sheets: &mut [SheetData],
    ) -> Option<()> {
        let source = snapshot.workbook_stream();
        let mut total = 0;
        let ends: Vec<_> = self
            .strings
            .iter()
            .map(|r| {
                total += r.len();
                (r.end, total)
            })
            .collect();
        let translate = |pos: usize| {
            let i = ends.partition_point(|&(end, _)| end <= pos);
            if i == 0 { pos } else { pos - ends[i - 1].1 }
        };
        // Validate the offsets before writing anything. An unusual producer
        // layout can still go through the existing row-block writer.
        let mut fields = Vec::new();
        let mut depth = 0usize;
        for record in Records::new(source, litchi_biff::Limits::default()).ok()? {
            let record = record.ok()?;
            let start = record.offset();
            let p = record.payload();
            match record.kind().get() {
                0x0809 => depth += 1,
                0x000a => depth = depth.saturating_sub(1),
                _ if depth != 1 => continue,
                k @ (BOUND_SHEET | INDEX) => {
                    let range = if k == INDEX { 12..p.len() } else { 0..4 };
                    for i in range.step_by(4) {
                        let n = u32::from_le_bytes(*p.get(i..)?.first_chunk()?) as usize;
                        let new = translate(n);
                        if n != new {
                            fields.push((start + 4 + i, new as u32, 4));
                        }
                    }
                },
                DBCELL => {
                    let back = u32::from_le_bytes(*p.first_chunk()?) as usize;
                    let first = start.checked_sub(back)?;
                    let new = translate(start) - translate(first);
                    if back == new {
                        continue;
                    }
                    fields.push((start + 4, new as u32, 4));
                    if source.get(first..first + 2)? != ROW.to_le_bytes() {
                        return None;
                    }
                    // The first distance starts at the end of the first ROW.
                    // Each subsequent one starts at the previous first cell.
                    let mut prev = first
                        + 4
                        + usize::from(u16::from_le_bytes(*source.get(first + 2..)?.first_chunk()?));
                    for i in (4..p.len()).step_by(2) {
                        let distance = usize::from(u16::from_le_bytes(*p.get(i..)?.first_chunk()?));
                        let next = prev + distance;
                        if next > start {
                            return None;
                        }
                        let shifted = translate(next) - translate(prev);
                        if shifted != distance {
                            fields.push((start + 4 + i, shifted as u32, 2));
                        }
                        prev = next;
                    }
                },
                _ => {},
            }
        }
        for (at, value, width) in fields {
            workbook[at..at + width].copy_from_slice(&value.to_le_bytes()[..width]);
        }
        let mut read = 0;
        let mut write = 0;
        for r in &self.strings {
            workbook.copy_within(read..r.start, write);
            write += r.start - read;
            read = r.end;
        }
        workbook.copy_within(read.., write);
        workbook.truncate(workbook.len() - total);
        for sheet in sheets {
            if !sheet
                .entries
                .last()
                .is_some_and(|entry| entry.kind_offset >= ends[0].0)
            {
                continue;
            }
            for entry in Arc::make_mut(&mut sheet.entries) {
                let offset = translate(entry.kind_offset);
                if let Some(value) = &mut entry.value_offset {
                    *value -= entry.kind_offset - offset;
                }
                entry.kind_offset = offset;
            }
        }
        Some(())
    }
}
