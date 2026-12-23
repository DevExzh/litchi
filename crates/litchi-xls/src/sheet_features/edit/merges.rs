//! Change only the adjacent MergeCells records of one worksheet.

use super::settings::{continued, globals, unique, unsupported};
use super::{Area, Edit, Error, RefusalKind, Result, Sheet, encode, refused, stream, u16_at};
use crate::merged_cells::{RECORD_TYPE, parse_mergecells_record};
use std::collections::HashSet;

/// One assignment to a worksheet's merged cells.
#[derive(Clone, Copy, Debug)]
#[non_exhaustive]
pub enum MergeChange<'a> {
    /// Merge each rectangle, keeping existing identical ranges.
    Add(&'a [Area]),
    /// Remove exact rectangles. A batch must name existing merges.
    Remove(&'a [Area]),
    /// Remove all merges wholly contained in the rectangle.
    Sweep(Area),
    /// Remove the merge beginning at this cell.
    Anchor(u16, u16),
}

fn invalid(reason: &'static str) -> Error {
    refused(RefusalKind::InvalidValue, reason)
}

impl From<crate::merged_cells::MergedCellRange> for Area {
    fn from(r: crate::merged_cells::MergedCellRange) -> Self {
        Self {
            first_row: r.first_row,
            last_row: r.last_row,
            first_column: r.first_col,
            last_column: r.last_col,
        }
    }
}

/// The rectangle as one integer, to look it up.
fn packed(area: &Area) -> u64 {
    [
        area.first_row,
        area.last_row,
        area.first_column,
        area.last_column,
    ]
    .iter()
    .fold(0, |bits, &edge| bits << 16 | u64::from(edge))
}

/// Worksheet merge geometry in record order, indexed by column.
/// Even a full-height merge needs only one interval per column.
#[derive(Debug, Default)]
pub struct MergeIndex {
    ranges: Vec<Area>,
    columns: Vec<Vec<u32>>,
}

impl MergeIndex {
    /// Index non-overlapping, multi-cell rectangles in the BIFF8 grid.
    ///
    /// # Errors
    ///
    /// Returns a refusal for an invalid rectangle or intersecting ranges.
    pub fn new(ranges: Vec<Area>) -> Result<Self> {
        let mut columns: Vec<Vec<u32>> = Vec::new();
        // The row above the position, so that the order is plain integers.
        let mut order: Vec<u64> = (0u64..)
            .zip(&ranges)
            .map(|(i, r)| u64::from(r.first_row) << 32 | i)
            .collect();
        order.sort_unstable();
        for i in order {
            let i = i as u32;
            let r = ranges[i as usize];
            if r.last_column > 255
                || r.first_column > r.last_column
                || r.first_row > r.last_row
                || r == Area::cell(r.first_row, r.first_column)
            {
                return Err(invalid(
                    "a merge requires at least two cells inside the XLS grid",
                ));
            }
            for col in r.first_column..=r.last_column {
                while columns.len() <= usize::from(col) {
                    columns.push(Vec::new());
                }
                let column = &mut columns[usize::from(col)];
                if column
                    .last()
                    .is_some_and(|&prev| ranges[prev as usize].last_row >= r.first_row)
                {
                    return Err(invalid("merged ranges cannot overlap"));
                }
                // Non-overlapping rectangles cannot outnumber the cells of a BIFF8 sheet.
                column.push(i);
            }
        }
        Ok(Self { ranges, columns })
    }

    fn lookup(&self, row: u16, col: u16) -> Option<usize> {
        let column = self.columns.get(usize::from(col))?;
        let i = column.partition_point(|&i| self.ranges[i as usize].last_row < row);
        let pos = *column.get(i)? as usize;
        (self.ranges[pos].first_row <= row).then_some(pos)
    }

    /// Only the newly requested ranges remain in the column index.
    fn check_owner(&self, kind: u16, data: &[u8]) -> Result<()> {
        use crate::list_object::{FEATURE11_RECORD_TYPE, FEATURE12_RECORD_TYPE, ISF_LIST};

        let (top, bottom, left, right) = match kind {
            // ARRAY, TABLE and ShrFmla start with a RefU.
            0x0221 | 0x0236 | 0x04bc if data.len() >= 6 => (
                u16_at(data, 0),
                u16_at(data, 2),
                u16::from(data[4]),
                u16::from(data[5]),
            ),
            // The first Ref8U follows the 27-byte feature header. The
            // optional future-record header range can be undefined.
            FEATURE11_RECORD_TYPE | FEATURE12_RECORD_TYPE if u16_at(data, 12) == ISF_LIST => {
                if data.len() < 35 || u16_at(data, 19) != 1 {
                    return Err(unsupported("ambiguous table range"));
                }
                (
                    u16_at(data, 27),
                    u16_at(data, 29),
                    u16_at(data, 31),
                    u16_at(data, 33),
                )
            },
            _ => return Ok(()),
        };
        for col in left..=right.min(255) {
            let Some(column) = self.columns.get(usize::from(col)) else {
                break;
            };
            let at = column.partition_point(|&i| self.ranges[i as usize].last_row < top);
            if column
                .get(at)
                .is_some_and(|&i| self.ranges[i as usize].first_row <= bottom)
            {
                return Err(unsupported(
                    "a merge cannot intersect a table or formula group",
                ));
            }
        }
        Ok(())
    }

    /// The merged range at this zero-based coordinate, including its anchor.
    #[must_use]
    pub fn covering(&self, row: u16, col: u16) -> Option<Area> {
        self.lookup(row, col).map(|i| self.ranges[i])
    }
}

pub(super) fn editable(bytes: &[u8], global: &super::Globals, layout: &Sheet) -> Result<()> {
    let records = &layout.records;
    let bof = records[0].payload(bytes);
    if bof.len() != 16
        || u16_at(bof, 0) != 0x0600
        || u16_at(bof, 2) != 0x0010
        || unique(records, stream::WS_BOOL)?
            .is_some_and(|r| u16_at(r.payload(bytes), 0) & 0x10 != 0)
    {
        return Err(unsupported("expected a BIFF8 worksheet"));
    }
    use crate::protection::{FILESHARING_TYPE, WRITEPROTECT_TYPE};
    for r in global.records.iter().chain(records) {
        if matches!(r.kind, FILESHARING_TYPE | WRITEPROTECT_TYPE)
            || crate::cell_values::transfer_protected_record(r.kind, r.payload(bytes))
        {
            return Err(refused(
                RefusalKind::Protected,
                "the workbook or worksheet is protected",
            ));
        }
    }
    Ok(())
}

impl Edit {
    /// Change merged ranges without rewriting any cell records.
    ///
    /// # Errors
    ///
    /// Refuses protected sheets, overlaps, malformed geometry and new
    /// merges that would conceal a value or formula.
    pub fn change_merges(&mut self, sheet: usize, change: MergeChange<'_>) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let bytes = &self.stream;
        let global = globals(bytes)?;
        let layout = Sheet::parse(bytes, global.worksheet(sheet)?)?;
        let records = &layout.records;
        editable(bytes, &global, &layout)?;
        let first = layout
            .find(RECORD_TYPE)
            .unwrap_or_else(|| layout.before_rank(10, &[]));
        let mut end = first;
        let mut existing = Vec::new();
        for (i, record) in records
            .iter()
            .enumerate()
            .filter(|(_, r)| r.kind == RECORD_TYPE)
        {
            let payload = record.payload(bytes);
            if i != end
                || i < layout.cells_end
                || continued(records, i)
                || payload.len() != 2 + 8 * usize::from(u16_at(payload, 0))
            {
                return Err(unsupported("ambiguous MergeCells records"));
            }
            parse_mergecells_record(payload, &mut existing)?;
            end += 1;
        }
        let mut ranges: Vec<_> = existing.into_iter().map(Area::from).collect();
        let old = ranges.len();
        match change {
            MergeChange::Add(add) => {
                let mut seen: HashSet<u64> = ranges.iter().map(packed).collect();
                for area in add {
                    if seen.insert(packed(area)) {
                        ranges.push(*area);
                    }
                }
                if ranges.len() != old {
                    let mut index = MergeIndex::new(ranges)?;
                    for column in &mut index.columns {
                        column.retain(|&i| i as usize >= old);
                    }
                    for r in records {
                        let data = r.payload(bytes);
                        let last = match r.kind {
                            // MulRk and all single-cell payloads except Blank.
                            0x00bd if data.len() >= 12 => u16_at(data, data.len() - 2),
                            0x0203 | 0x0205 | 0x027e | 0x00fd | 0x0006 | 0x0204 | 0x00d6 => {
                                u16_at(data, 2)
                            },
                            _ => {
                                index.check_owner(r.kind, data)?;
                                continue;
                            },
                        };
                        let row = u16_at(data, 0);
                        for col in u16_at(data, 2)..=last.min(255) {
                            if let Some(i) = index.lookup(row, col)
                                && (index.ranges[i].first_row, index.ranges[i].first_column)
                                    != (row, col)
                            {
                                return Err(unsupported(
                                    "a merged cell would hide a value or formula",
                                ));
                            }
                        }
                    }
                    ranges = index.ranges;
                }
            },
            MergeChange::Anchor(..) | MergeChange::Remove(_) | MergeChange::Sweep(_) => {
                let exact = match change {
                    MergeChange::Remove(exact) => exact,
                    _ => &[],
                };
                let mut pending: HashSet<u64> = exact.iter().map(packed).collect();
                ranges.retain(|a| match change {
                    MergeChange::Anchor(row, col) => (a.first_row, a.first_column) != (row, col),
                    MergeChange::Sweep(rect) => {
                        a.first_row < rect.first_row
                            || a.first_column < rect.first_column
                            || a.last_row > rect.last_row
                            || a.last_column > rect.last_column
                    },
                    _ => !pending.remove(&packed(a)),
                });
                // One rectangle without any merge is already unmerged.
                if !pending.is_empty()
                    && (exact.len() > 1 || ranges.iter().any(|a| a.overlaps(exact[0])))
                {
                    return Err(invalid("unmerge requires the exact merged range"));
                }
            },
        }
        if old != ranges.len() {
            let mut replacement = Vec::new();
            // [MS-XLS] 2.4.168 limits cmcs even when another Ref8 would fit.
            for chunk in ranges.chunks(1026) {
                let mut payload = (chunk.len() as u16).to_le_bytes().to_vec();
                for &range in chunk {
                    encode::ref8(&mut payload, range);
                }
                replacement.extend(stream::record(RECORD_TYPE, &payload)?);
            }
            self.replace(&layout, first, end, &replacement)?;
        }
        self.operations = next;
        Ok(())
    }
}
