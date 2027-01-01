//! Only whole-line edits move row and column layout. A packed cell
//! record may straddle either edge, so move its contiguous pieces separately.

use super::*;
use crate::sheet_features::{Area, edit::CellShift};

pub(super) mod axis;
mod dependencies;
mod features;
mod lines;
mod lists;
mod objects;
mod panes;
mod results;
mod rule;
mod shared;

fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedOperation, "shift cells", reason)
}

#[derive(Clone, Copy)]
pub(crate) struct Band {
    pub(crate) area: Area,
    vertical: bool,
    pub(crate) insert: bool,
    line: Option<AxisShift>,
}

impl Band {
    pub(crate) fn new(area: Area, direction: CellShift) -> Self {
        Self {
            area,
            line: None,
            vertical: matches!(direction, CellShift::Up | CellShift::Down),
            insert: matches!(direction, CellShift::Down | CellShift::Right),
        }
    }

    // Coordinates along the movement, then across it.
    fn axes(self, a: Area) -> [u16; 4] {
        let Area {
            first_row: r,
            last_row: s,
            first_column: c,
            last_column: d,
        } = a;
        if self.vertical {
            [r, s, c, d]
        } else {
            [c, d, r, s]
        }
    }

    fn rect(self, a: u16, b: u16, x: u16, y: u16) -> Area {
        if self.vertical {
            Area::new(a, x, b, y)
        } else {
            Area::new(x, a, y, b)
        }
    }

    fn deletes(self, area: Area) -> bool {
        !self.insert
            && self.area.first_row <= area.first_row
            && self.area.first_column <= area.first_column
            && self.area.last_row >= area.last_row
            && self.area.last_column >= area.last_column
    }

    fn touches(self, area: Area) -> bool {
        let [start, _, low, high] = self.axes(self.area);
        let [_, b, x, y] = self.axes(area);
        b >= start && y >= low && x <= high
    }

    /// Excel changes a reference along the shift only if it fits across
    /// the band. Deleting an entire side can trim it across the band too.
    pub(crate) fn moved(self, area: Area) -> Result<Option<Area>> {
        let [start, end, low, high] = self.axes(self.area);
        let [mut a, mut b, mut x, mut y] = self.axes(area);
        if !self.touches(area) {
            return Ok(Some(area));
        }
        if x >= low && y <= high {
            let max = if self.vertical { u16::MAX } else { 255 };
            let count = u32::from(end) + 1 - u32::from(start);
            let shift = |v| {
                u32::from(v)
                    .checked_add(count)
                    .filter(|&n| n <= u32::from(max))
                    .map(|v| v as u16)
                    .ok_or_else(|| refused("shift would push cells outside the XLS worksheet"))
            };
            let pinned = a != b && b == max;
            if a == 0 && b == max {
                return Ok(Some(area));
            }
            if self.insert {
                if !pinned {
                    b = shift(b)?;
                }
                if a >= start {
                    a = shift(a)?;
                }
            } else if a >= start && b <= end {
                return Ok(None);
            } else {
                if a >= start {
                    a = (a.saturating_sub(count as u16)).max(start);
                }
                b = if pinned {
                    b
                } else if b <= end {
                    start - 1
                } else {
                    b - count as u16
                };
            }
        } else if !self.insert && a >= start && b <= end {
            if x >= low {
                x = high + 1;
            }
            if y <= high {
                y = low - 1;
            }
        }
        Ok(Some(self.rect(a, b, x, y)))
    }

    /// Split ranges of rules into unaffected strips and the moving strip.
    fn pieces(self, area: Area, out: &mut Vec<Area>) -> Result<()> {
        if !self.touches(area) {
            out.push(area);
            return Ok(());
        }
        let [_, _, low, high] = self.axes(self.area);
        let [a, b, x, y] = self.axes(area);
        if x < low {
            out.push(self.rect(a, b, x, low - 1));
        }
        out.extend(self.moved(self.rect(a, b, x.max(low), y.min(high)))?);
        if y > high {
            out.push(self.rect(a, b, high + 1, y));
        }
        Ok(())
    }

    fn packed(self, bytes: Vec<u8>, row: u16, first: u16, out: &mut Vec<Vec<u8>>) -> Result<()> {
        let last = binary::read_u16_le_at(&bytes, bytes.len() - 2)?;
        let area = Area::new(row, first, row, last);
        if last < first || last > 255 {
            return Err(refused("invalid XLS packed cell range"));
        }
        let mut cuts = [first, last + 1, last + 1, last + 1];
        if self.touches(area) {
            cuts[1] = self.area.first_column.clamp(first, last + 1);
            cuts[2] = (self.area.last_column + 1).clamp(first, last + 1);
        }
        if cuts[1] == last + 1 || cuts[2] == first || (cuts[1] == first && cuts[2] == last + 1) {
            out.push(bytes);
            return Ok(());
        }
        let rk = record_kind(&bytes)? == MUL_RK;
        let items = rk.then(|| decode_rk_items(&bytes)).transpose()?;
        let styles = (!rk)
            .then(|| decode_blank_styles(&bytes))
            .transpose()?
            .unwrap_or_default();
        if !rk && styles.len() != usize::from(last - first + 1) {
            return Err(refused("invalid XLS packed blank range"));
        }
        for pair in cuts.windows(2).filter(|p| p[0] < p[1]) {
            let range = usize::from(pair[0] - first)..usize::from(pair[1] - first);
            out.push(if let Some((_, _, v)) = &items {
                encode_rk_segment(row, pair[0], &v[range])?
            } else {
                encode_blank_segment(row, pair[0], &styles[range])?
            });
        }
        Ok(())
    }
}

pub(super) fn move_rows(
    rows: &mut BTreeMap<u16, RowData>,
    band: Option<Band>,
    defaults: Option<u32>,
) -> Result<()> {
    let whole_rows = band.filter(|b| b.vertical && b.line.is_some());
    let mut pending = Vec::new();
    for (&row, data) in rows.iter_mut() {
        if let Some(AxisShift::Columns {
            start,
            count,
            insert,
        }) = band.and_then(|b| b.line)
        {
            data.stored_extents = data.stored_extents.and_then(|extents| {
                shift_stored_extents(extents, start.into(), count.into(), insert)
            });
        }
        let records = std::mem::take(&mut data.cell_records);
        let mut parts = Vec::with_capacity(records.len());
        for record in records {
            if let Some(band) = band
                && matches!(record_kind(&record)?, MUL_RK | MUL_BLANK)
            {
                let col = u16::from(cell_column(&record)?);
                band.packed(record, row, col, &mut parts)?;
            } else {
                parts.push(record);
            }
        }
        let mut dest = Some(row);
        let mut moved = Vec::new();
        let mut cleared = false;
        let mut drop_string = false;
        for mut record in parts {
            let kind = record_kind(&record)?;
            if kind == FORMULA {
                // A cleared FormulaValue can no longer own a String. Its
                // group, if any, stands between those two records.
                cleared = record
                    .get(4..)
                    .is_some_and(crate::records::formula_is_pending);
            }
            if kind != CONTINUE {
                drop_string = kind == STRING && cleared;
            }
            if drop_string {
                continue;
            }
            if is_cell_record(kind)
                && let Some(band) = band
            {
                let col = u16::from(cell_column(&record)?);
                let point = Area::cell(row, col);
                let Some(to) = band.moved(point)? else {
                    dest = None;
                    continue;
                };
                dest = Some(to.first_row);
                if to != point {
                    write_formula_u16(&mut record, 4, to.first_row)?;
                    write_formula_u16(&mut record, 6, to.first_column)?;
                    if matches!(kind, MUL_RK | MUL_BLANK) && to.first_column != col {
                        let at = record.len() - 2;
                        let last = binary::read_u16_le_at(&record, at)?;
                        let end = band
                            .moved(Area::cell(row, last))?
                            .ok_or_else(|| refused("shift splits a packed cell range"))?;
                        write_formula_u16(&mut record, at, end.first_column)?;
                    }
                }
            }
            if let Some(target) = dest {
                if target == row || whole_rows.is_some() {
                    data.cell_records.push(record);
                } else {
                    moved.push(record);
                }
            }
        }
        if let Some(first) = moved.first() {
            pending.push((binary::read_u16_le_at(first, 4)?, moved));
        }
    }
    // Each ROW still owns its original cells, now at their new coordinates.
    if let Some(band) = whole_rows {
        for (row, mut data) in std::mem::take(rows) {
            if let Some(to) = band.moved(Area::cell(row, 0))? {
                write_formula_u16(&mut data.row_record, 4, to.first_row)?;
                rows.insert(to.first_row, data);
            }
        }
    }
    for (row, records) in pending {
        let col = cell_column(&records[0])?;
        if let std::collections::btree_map::Entry::Vacant(entry) = rows.entry(row) {
            entry.insert(sizes::new_row(row, defaults)?);
        }
        let data = rows
            .get_mut(&row)
            .ok_or(Error::Internal("shifted row missing"))?;
        let pos =
            cell_insertion_position(&data.cell_records, Reference::new(row.into(), col.into())?)?;
        data.cell_records.splice(pos..pos, records);
    }
    Ok(())
}

pub(crate) fn shift_cells(
    workbook: &mut Vec<u8>,
    tab: usize,
    band: Band,
    limits: &SourceLimits,
) -> Result<()> {
    let records = raw_records(workbook)?;
    let bounds = bound_sheets_in(workbook, &records)?;
    let target = worksheet_range_in(&bounds, workbook.len(), tab)?;
    if target.is_empty() || target.end > workbook.len() {
        return Err(refused("missing XLS worksheet"));
    }
    let mut splits = shared::Splits::default();
    let (changed, results) =
        band.dependencies(workbook, &records, tab, target.clone(), limits, &mut splits)?;
    if !changed && band.features(&workbook[target.clone()], &splits)? == workbook[target.clone()] {
        return Ok(());
    }
    let strings = results.invalidate(band, workbook, &records);
    rebuild_sheets(
        workbook,
        &bounds,
        &strings,
        tab,
        Some((target, &splits)),
        band,
    )?;
    if !band.insert
        && let Some(sst) = records.iter().find(|r| r.kind == super::super::SST)
    {
        let total = raw_records(workbook)?
            .iter()
            .filter(|r| r.kind == LABEL_SST)
            .count() as u32;
        let p = workbook
            .get_mut(sst.start + 4..sst.end)
            .and_then(|p| p.get_mut(..4))
            .ok_or_else(|| refused("invalid XLS shared string table"))?;
        p.copy_from_slice(&total.to_le_bytes());
    }
    Ok(())
}

fn rebuild_sheets(
    workbook: &mut Vec<u8>,
    bounds: &[BoundSheet],
    strings: &[usize],
    tab: usize,
    target: Option<(std::ops::Range<usize>, &shared::Splits)>,
    band: Band,
) -> Result<()> {
    let mut positions: Vec<_> = bounds.iter().map(|b| b.position as usize).collect();
    positions.sort_unstable();
    positions.push(workbook.len());
    // Rebuild each affected sheet once at its original position. The
    // workbook splice relocates its INDEX when earlier sheets change size.
    let mut replacements = Vec::new();
    for pair in positions.windows(2).rev() {
        let range = pair[0]..pair[1];
        let current = target.as_ref().filter(|(sheet, _)| *sheet == range);
        if current.is_none()
            && !strings
                .get(strings.partition_point(|&n| n < range.start))
                .is_some_and(|pos| range.contains(pos))
        {
            continue;
        }
        let bytes = workbook
            .get(range.clone())
            .ok_or_else(|| refused("invalid XLS sheet bounds"))?;
        let sheet;
        let bytes = if let Some((_, splits)) = current {
            sheet = band.features(bytes, splits)?;
            sheet.as_slice()
        } else {
            bytes
        };
        let replacement = rebuild_sheet(
            bytes,
            range.start,
            tab,
            RowEdit::Shift(current.map(|_| band)),
            &[],
            &[],
            &[],
        )?;
        replacements.push((range.start, range.end, replacement));
    }
    replace_ranges_and_adjust_bounds(workbook, &replacements)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn packed_segments_retain_their_styles_and_last_column() {
        let styles = [15, 16, 17, 18];
        let items = styles.map(|style| (style, 6));
        let rows = || {
            let mut rows = BTreeMap::new();
            for (row, record) in [
                (0, encode_blank_segment(0, 252, &styles).unwrap()),
                (1, encode_rk_segment(1, 252, &items).unwrap()),
            ] {
                rows.insert(
                    row,
                    RowData {
                        row_record: Vec::new(),
                        cell_records: vec![record],
                        stored_extents: None,
                    },
                );
            }
            rows
        };
        let area = Area::new(0, 253, 1, 253);
        assert!(move_rows(&mut rows(), Some(Band::new(area, CellShift::Right)), None).is_err());
        let mut rows = rows();
        move_rows(&mut rows, Some(Band::new(area, CellShift::Left)), None).unwrap();
        assert_eq!(
            rows[&0].cell_records[1],
            encode_blank_segment(0, 253, &styles[2..]).unwrap()
        );
        assert_eq!(
            rows[&1].cell_records[1],
            encode_rk_segment(1, 253, &items[2..]).unwrap()
        );
    }
}
