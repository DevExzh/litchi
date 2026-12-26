//! BIFF8 worksheet filter columns and their matching drop-down state.

use super::{Area, Edit, Result, refused, stream, u16_at, u32_at};
use crate::autofilter::{
    FilterCondition, FilterJoin, FilterOperator as Op, FilterValue, parse_autofilter,
};
use crate::cell::error_text;
use crate::sheet_features::WorksheetRecords;
use crate::writer::AutoFilterConditionWrite as Operand;
use litchi_core::edit::RefusalKind;

/// One column of a worksheet auto-filter, relative to the first column.
#[derive(Clone, Debug)]
pub struct FilterColumn {
    /// Zero-based column offset.
    pub index: u16,
    /// Whether either comparison suffices.
    pub or: bool,
    /// The second operand is absent for a single comparison.
    pub conditions: [Operand; 2],
    /// The top flag, percentage flag and requested amount, in that order.
    pub rank: Option<(bool, bool, u16)>,
    /// Read-only extended filter type, when the classic operands cannot represent it.
    pub extension: Option<u32>,
}

/// The error values that a cell and a condition can hold.
static ERRORS: [u8; 7] = [0x00, 0x07, 0x0f, 0x17, 0x1d, 0x24, 0x2a];

fn operand(c: FilterCondition, kind: u8) -> Option<Operand> {
    let operator = match c.operator {
        Op::LessThan => 1,
        Op::Equal => 2,
        Op::LessOrEqual => 3,
        Op::GreaterThan => 4,
        Op::NotEqual => 5,
        Op::GreaterOrEqual => 6,
        Op::NoFilter => 0,
    };
    Some(match c.value {
        FilterValue::None if kind == 0 => Operand::None,
        FilterValue::Rk(value) | FilterValue::Number(value) => Operand::Number { operator, value },
        FilterValue::String(value) => match value.parse::<f64>() {
            Ok(n) if n.is_finite() && n.to_string() == value => {
                Operand::Number { operator, value: n }
            },
            _ => Operand::String { operator, value },
        },
        FilterValue::Bool(value) => Operand::Bool { operator, value },
        FilterValue::Error(code) if ERRORS.contains(&code) => Operand::String {
            operator,
            value: error_text(code),
        },
        FilterValue::MatchAll => Operand::MatchAll {
            operator: if kind == 0x0e { 5 } else { 2 },
        },
        _ => return None,
    })
}

impl WorksheetRecords<'_> {
    /// Read the worksheet's criteria without decoding its cells or table filters.
    pub fn filter_columns(&self) -> Vec<FilterColumn> {
        let mut columns = Vec::new();
        for record in &self.layout.records[..self.layout.dimensions] {
            let data = record.payload(&self.reader.bytes);
            if record.kind == stream::AUTO_FILTER12 {
                let index = u16_at(data, 12);
                columns.retain(|c: &FilterColumn| c.index != index);
                columns.push(FilterColumn {
                    index,
                    conditions: [Operand::None, Operand::None],
                    or: false,
                    rank: None,
                    extension: Some(u32_at(data, 18)),
                });
            } else if record.kind == stream::AUTO_FILTER {
                let column = FilterColumn::classic(data);
                columns.push(column);
            }
        }
        columns
    }
}

impl FilterColumn {
    fn classic(data: &[u8]) -> Self {
        let flags = u16_at(data, 2);
        let mut column = FilterColumn {
            index: u16_at(data, 0),
            conditions: [Operand::None, Operand::None],
            or: false,
            rank: None,
            extension: Some(u32::MAX),
        };
        if let Ok(c) = parse_autofilter(data)
            && let Some(first) = operand(c.condition1, data[4])
            && let Some(second) = operand(c.condition2, data[14])
        {
            column.conditions = [first, second];
            // Excel can leave the join bit set beside a single condition.
            column.or = c.join == FilterJoin::Or && !matches!(column.conditions[1], Operand::None);
            column.rank = c
                .is_top10
                .then_some((flags & 32 != 0, flags & 64 != 0, flags >> 7));
            column.extension = None;
        }
        column
    }

    fn encode(&self, out: &mut Vec<u8>) -> Result<()> {
        let start = out.len();
        let mut errors = [None; 2];
        let mut operands = self.conditions.clone();
        for (operand, error) in operands.iter_mut().zip(&mut errors) {
            // An error value has its own operand form, without a string.
            if let Operand::String { operator, value } = operand
                && value.starts_with('#')
                && let Some(code) = ERRORS.iter().find(|code| error_text(**code) == *value)
            {
                *error = Some(*code);
                *operand = Operand::Bool {
                    operator: *operator,
                    value: false,
                };
            }
        }
        let [a, b] = &operands;
        crate::writer::biff::write_autofilter(out, self.index, self.or, false, false, false, a, b)?;
        let bytes = &mut out[start + 4..];
        if let Some((top, percent, n)) = self.rank {
            let flags = 16 | u16::from(top) << 5 | u16::from(percent) << 6 | n << 7;
            bytes[2..4].copy_from_slice(&flags.to_le_bytes());
            return Ok(());
        }
        for (slot, op) in operands.iter().enumerate() {
            let at = 4 + 10 * slot;
            if matches!(op, Operand::MatchAll { operator: 5 }) {
                bytes[at] = 0x0e;
            }
            if let Some(code) = errors[slot] {
                bytes[at + 2] = code;
                bytes[at + 3] = 1;
            }
            // fSimple1 and fSimple2: a string without wildcards (its
            // fCompare byte is set), blanks or non-blanks.
            if matches!(bytes[at], 0x0c | 0x0e) || bytes[at] == 6 && bytes[at + 7] != 0 {
                bytes[2] |= 4 << slot;
            }
        }
        Ok(())
    }
}

impl Edit {
    /// The formula cells of `area` below its header that have no stored
    /// result, in row order: an empty result marked for calculation.
    ///
    /// # Errors
    /// Returns an error if the worksheet records cannot be read.
    pub fn uncalculated(&mut self, sheet: usize, area: Area) -> Result<Vec<(u16, u16)>> {
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let mut cells: Vec<_> = layout.records[layout.dimensions + 1..layout.cells_end]
            .iter()
            .filter(|r| r.kind == 0x06)
            .map(|r| r.payload(&self.stream))
            .filter(|p| p.len() >= 16 && p[6] == 3 && p[12..14] == [0xff; 2] && p[14] & 1 != 0)
            .map(|p| (u16_at(p, 0), u16_at(p, 2)))
            .filter(|(row, column)| {
                (area.first_row + 1..=area.last_row).contains(row)
                    && (area.first_column..=area.last_column).contains(column)
            })
            .collect();
        cells.sort_unstable();
        Ok(cells)
    }

    /// Set the filter area and the complete set of column conditions. `hidden`
    /// states for each row below the header whether the filter hides it;
    /// `None` leaves the row as it is.
    ///
    /// # Errors
    /// Refuses columns outside the area, repeated columns and opaque extensions.
    pub fn set_filter_columns(
        &mut self,
        sheet: usize,
        area: Area,
        columns: &[FilterColumn],
        hidden: &[Option<bool>],
    ) -> Result<()> {
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let header = &layout.records[..layout.dimensions];
        if header.iter().any(|r| r.kind == stream::AUTO_FILTER12)
            || columns.iter().any(|c| c.extension.is_some())
        {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "the worksheet has an extended filter (a list, color, icon or date), which is read-only",
            ));
        }
        let mut bytes = Vec::new();
        let mut previous = None;
        let mut original = header
            .iter()
            .filter(|r| r.kind == stream::AUTO_FILTER)
            .peekable();
        for c in columns {
            if previous.is_some_and(|p| p >= c.index)
                || c.index > area.last_column.saturating_sub(area.first_column)
                || c.rank
                    .is_some_and(|(_, pct, n)| n == 0 || n > if pct { 100 } else { 500 })
            {
                return Err(refused(
                    RefusalKind::InvalidValue,
                    "invalid XLS filter column",
                ));
            }
            previous = Some(c.index);
            let start = bytes.len();
            c.encode(&mut bytes)?;
            // Preserve the producer's exact representation of every unchanged
            // condition, including RK operands, comparison flags and string width.
            while original
                .next_if(|r| u16_at(r.payload(&self.stream), 0) < c.index)
                .is_some()
            {}
            if let Some(r) = original.next_if(|r| u16_at(r.payload(&self.stream), 0) == c.index) {
                let old = FilterColumn::classic(r.payload(&self.stream));
                let mut canonical = Vec::new();
                // The conditions of a ranking filter are ignored.
                if old.extension.is_none()
                    && (old.rank.is_some() && old.rank == c.rank
                        || old.encode(&mut canonical).is_ok() && canonical == bytes[start..])
                {
                    bytes.truncate(start);
                    bytes.extend_from_slice(r.bytes(&self.stream));
                }
            }
        }
        if area.last_column > 255
            || area.first_column > area.last_column
            || area.first_row == u16::MAX
            || area.first_row > area.last_row
            || hidden.len() != usize::from(area.last_row - area.first_row)
        {
            return Err(refused(
                RefusalKind::InvalidValue,
                "invalid XLS filter rows",
            ));
        }
        if header
            .iter()
            .any(|r| r.kind == 0x12 && u16_at(r.payload(&self.stream), 0) != 0)
        {
            return Err(refused(
                RefusalKind::Protected,
                "the worksheet is protected",
            ));
        }
        // Moving the filter shows the rows of its old range.
        let mut hidden = hidden.to_vec();
        if hidden.contains(&None) {
            for r in &layout.records[layout.dimensions + 1..layout.cells_end] {
                let data = r.payload(&self.stream);
                if r.kind == ROW && data.len() >= 16 {
                    let i = usize::from(u16_at(data, 0).wrapping_sub(area.first_row + 1));
                    if let Some(row) = hidden.get_mut(i).filter(|row| row.is_none()) {
                        *row = Some(data[12] & 0x20 != 0);
                    }
                }
            }
        }
        self.set_auto_filter(sheet, Some(area))?;
        let (_, layout) = self.sheet(sheet)?;
        let header = &layout.records[..layout.dimensions];
        let info = header
            .iter()
            .position(|r| r.kind == stream::AUTO_FILTER_INFO)
            .ok_or_else(|| {
                refused(
                    RefusalKind::UnsupportedOperation,
                    "missing XLS AutoFilterInfo",
                )
            })?;
        let count = header[info + 1..]
            .iter()
            .take_while(|r| r.kind == stream::AUTO_FILTER)
            .count();
        if header
            .iter()
            .filter(|r| r.kind == stream::AUTO_FILTER)
            .count()
            != count
        {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "noncontiguous XLS filter columns",
            ));
        }
        let mode = header.iter().position(|r| r.kind == stream::FILTER_MODE);
        self.replace(&layout, info + 1, info + 1 + count, &bytes)?;
        if columns.is_empty() {
            if let Some(i) = mode {
                let (_, layout) = self.sheet(sheet)?;
                self.replace(&layout, i, i + 1, &[])?;
            }
        } else if mode.is_none() {
            self.insert(&layout, info, &stream::record(stream::FILTER_MODE, &[])?)?;
        }
        // Re-locate the row table after the header splices. Its INDEX can
        // itself change length when the filter hides previously empty rows.
        let (_, layout) = self.sheet(sheet)?;
        self.filter_arrows(&layout, area, columns)?;
        self.filter_rows(&layout, area.first_row + 1, &hidden)
    }

    /// Apply the sheet's range shortcut without dropping active criteria.
    ///
    /// # Errors
    /// Refuses a protected sheet or a resize that needs new column conditions.
    pub fn set_filter_range(&mut self, sheet: usize, area: Option<Area>) -> Result<()> {
        self.ensure_ready()?;
        let (globals, layout) = self.sheet(sheet)?;
        let header = &layout.records[..layout.dimensions];
        let old = header.iter().any(|r| r.kind == stream::AUTO_FILTER_INFO);
        if area.is_some_and(|a| {
            a.first_row == u16::MAX || a.first_column > a.last_column || a.first_row > a.last_row
        }) {
            return Err(refused(
                RefusalKind::InvalidValue,
                "invalid XLS filter range",
            ));
        }
        if (!old && area.is_none())
            || (old
                && area.is_some()
                && super::read::filter_database(&self.stream, &globals, sheet).map(|(_, a)| a)
                    == area)
        {
            return Ok(());
        }
        if header
            .iter()
            .any(|r| r.kind == 0x12 && u16_at(r.payload(&self.stream), 0) != 0)
        {
            return Err(refused(
                RefusalKind::Protected,
                "the worksheet is protected",
            ));
        }
        if old
            && area.is_some()
            && header
                .iter()
                .any(|r| matches!(r.kind, stream::AUTO_FILTER | stream::AUTO_FILTER12))
        {
            return Err(refused(
                RefusalKind::UnsupportedProperty,
                "the filter has criteria: set the range on the autofilter node instead",
            ));
        }
        self.set_auto_filter(sheet, area)
    }

    /// Return the used worksheet rectangle recorded in Dimensions.
    ///
    /// # Errors
    /// Returns an error if the tab or worksheet records cannot be read.
    pub fn used_area(&mut self, sheet: usize) -> Result<Option<Area>> {
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let data = layout.records[layout.dimensions].payload(&self.stream);
        let rows = u32_at(data, 4);
        let cols = u16_at(data, 10);
        let start = u32_at(data, 0);
        let left = u16_at(data, 8);
        Ok(
            (start < rows && left < cols && rows <= 65536 && cols <= 256)
                .then(|| Area::new(start as u16, left, (rows - 1) as u16, cols - 1)),
        )
    }
}

const ROW: u16 = 0x208;

// Excel stores the filtered state in the Row record's hidden bit.
pub(super) fn clear_rows(bytes: &mut [u8], layout: &stream::Sheet, area: Area) {
    for r in &layout.records[layout.dimensions + 1..layout.cells_end] {
        if r.kind == ROW && r.payload(bytes).len() >= 16 {
            let row = u16_at(r.payload(bytes), 0);
            if row > area.first_row && row <= area.last_row {
                bytes[r.start + 16] &= !0x20;
            }
        }
    }
}

impl Edit {
    // Excel's UI drop-downs have an empty item formula. Preserve the
    // entire object apart from LbsDropData.fFiltered, including its ID.
    fn filter_arrows(
        &mut self,
        layout: &stream::Sheet,
        area: Area,
        columns: &[FilterColumn],
    ) -> Result<()> {
        let Some(block) = super::super::drawing::Block::parse(&self.stream, layout)? else {
            return Ok(());
        };
        let validation = layout
            .find(stream::DVAL)
            .map(|i| u32_at(layout.records[i].payload(&self.stream), 10));
        for object in block.objects {
            let (Some((0x14, id)), Some(anchor)) = (object.obj, object.anchor) else {
                continue;
            };
            let col = u16_at(&anchor, 2);
            if validation == Some(u32::from(id))
                || u16_at(&anchor, 6) != area.first_row
                || !(area.first_column..=area.last_column).contains(&col)
            {
                continue;
            }
            let Some(obj) = layout.records[object.records.0..object.records.1]
                .iter()
                .find(|r| r.kind == stream::OBJ)
            else {
                continue;
            };
            let p = obj.payload(&self.stream);
            if p.len() >= 66
                && u16_at(p, 8) & 0x100 != 0
                && u16_at(p, 46) == 0x13
                && u16_at(p, 50) == 0
            {
                let active = columns.iter().any(|c| c.index == col - area.first_column);
                let flags = &mut self.stream[obj.start + 4 + 60];
                *flags = *flags & !8 | u8::from(active) << 3;
            }
        }
        Ok(())
    }

    // Only missing hidden rows need new records. On an ordinary populated
    // sheet leave every byte except the hidden bits in place.
    fn filter_rows(
        &mut self,
        layout: &stream::Sheet,
        first: u16,
        hidden: &[Option<bool>],
    ) -> Result<()> {
        const DB_CELL: u16 = 0xd7;
        let unsupported = || {
            refused(
                RefusalKind::UnsupportedContent,
                "the row table of the worksheet is damaged",
            )
        };
        let records = &layout.records[layout.dimensions + 1..layout.cells_end];
        let mut absent: Vec<_> = hidden.iter().map(|h| *h == Some(true)).collect();
        for r in records.iter().filter(|r| r.kind == ROW) {
            if r.payload(&self.stream).len() < 16 {
                return Err(unsupported());
            }
            let i = usize::from(u16_at(r.payload(&self.stream), 0).wrapping_sub(first));
            if let Some(flag) = absent.get_mut(i) {
                let byte = &mut self.stream[r.start + 16];
                if let Some(hide) = hidden[i] {
                    *byte = (*byte & !0x20) | (u8::from(hide) << 5);
                }
                *flag = false;
            }
        }
        if !absent.contains(&true) {
            return Ok(());
        }
        let unsupported = || {
            refused(
                RefusalKind::UnsupportedContent,
                "the row table of the worksheet cannot take new rows for the filter to hide: \
                 end the filter range at the last row with data",
            )
        };
        let header = &layout.records[..layout.dimensions];
        let find = |kind| header.iter().find(|r| r.kind == kind);
        let height = find(0x225).map_or(255, |r| u16_at(r.payload(&self.stream), 2) & 0x7fff);
        let mut missing = (u32::from(first)..)
            .zip(absent)
            .filter(|(_, hide)| *hide)
            .peekable();
        let mut staged = Vec::new();
        let mut add = |staged: &mut Vec<u8>, before: u32| -> Result<()> {
            while let Some((row, _)) = missing.next_if(|(row, _)| *row < before) {
                crate::writer::biff::write_row(staged, row, 0, 0, height, true)?;
            }
            Ok(())
        };
        let index = find(stream::INDEX);
        // An index needs its rows in front of the cells. Without one there
        // are no offsets, and each row goes in front of the next higher one.
        for r in records {
            match r.kind {
                ROW => add(&mut staged, u16_at(r.payload(&self.stream), 0).into())?,
                DB_CELL => continue,
                _ if index.is_some() => continue,
                _ => {},
            }
            staged.extend_from_slice(r.bytes(&self.stream));
        }
        add(&mut staged, u32::MAX)?;
        let dim = layout.records[layout.dimensions];
        let end = records.last().map_or(dim.end, |r| r.end);
        let Some(index) = index else {
            stream::splice(&mut self.stream, dim.end, end, &staged)?;
            return Ok(());
        };
        for r in records.iter().filter(|r| !matches!(r.kind, ROW | DB_CELL)) {
            staged.extend_from_slice(r.bytes(&self.stream));
        }
        let width = find(0x55).ok_or_else(unsupported)?;
        if width.start < index.end || dim.payload(&self.stream).len() != 14 {
            return Err(unsupported());
        }
        let plan = crate::writer::row_blocks::RowBlockLayoutPlan::generate_from_staged(
            index.start as u64,
            (dim.end - index.end) as u64,
            (width.start - index.end) as u64,
            &staged,
        )
        .map_err(|_| unsupported())?;
        let (mut bytes, table) = plan.into_records();
        bytes.extend_from_slice(&self.stream[index.end..dim.end]);
        bytes.extend_from_slice(&table);
        stream::splice(&mut self.stream, index.start, end, &bytes)?;
        Ok(())
    }
}

#[cfg(test)]
mod tests;
