//! BIFF8 worksheet filter columns and their matching drop-down state.

use super::{Area, Edit, Result, refused, stream, u16_at, u32_at};
use crate::autofilter::{
    FilterCondition, FilterJoin, FilterOperator as Op, FilterValue, parse_autofilter,
};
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
            column.or = c.join == FilterJoin::Or;
            column.rank = c
                .is_top10
                .then_some((flags & 32 != 0, flags & 64 != 0, flags >> 7));
            column.extension = None;
        }
        column
    }

    fn encode(&self, out: &mut Vec<u8>) -> Result<()> {
        let start = out.len();
        let [a, b] = &self.conditions;
        crate::writer::biff::write_autofilter(out, self.index, self.or, false, false, false, a, b)?;
        let bytes = &mut out[start + 4..];
        if let Some((top, percent, n)) = self.rank {
            let flags = 16 | u16::from(top) << 5 | u16::from(percent) << 6 | n << 7;
            bytes[2..4].copy_from_slice(&flags.to_le_bytes());
        }
        for (slot, op) in self.conditions.iter().enumerate() {
            if matches!(op, Operand::MatchAll { operator: 5 }) {
                bytes[4 + 10 * slot] = 0x0e;
            }
        }
        Ok(())
    }
}

impl Edit {
    /// Set the filter area and the complete set of column conditions. Row
    /// visibility must correspond to the same snapshot of the worksheet.
    ///
    /// # Errors
    /// Refuses columns outside the area, repeated columns and opaque extensions.
    pub fn set_filter_columns(
        &mut self,
        sheet: usize,
        area: Area,
        columns: &[FilterColumn],
        hidden: &[bool],
    ) -> Result<()> {
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let header = &layout.records[..layout.dimensions];
        if header.iter().any(|r| r.kind == stream::AUTO_FILTER12) {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "XLS extended filter criteria are read-only",
            ));
        }
        let mut bytes = Vec::new();
        let mut previous = None;
        let mut original = header
            .iter()
            .filter(|r| r.kind == stream::AUTO_FILTER)
            .peekable();
        for c in columns {
            if c.extension.is_some()
                || previous.is_some_and(|p| p >= c.index)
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
                if old.extension.is_none()
                    && old.encode(&mut canonical).is_ok()
                    && canonical == bytes[start..]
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
        self.filter_rows(&layout, area.first_row + 1, hidden)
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
                "resize a filtered worksheet on its auto-filter node",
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

// Excel stores the filtered state in the Row record's hidden bit.
pub(super) fn clear_rows(bytes: &mut [u8], layout: &stream::Sheet, area: Area) {
    for r in &layout.records[layout.dimensions + 1..layout.cells_end] {
        if r.kind == 0x208 && r.payload(bytes).len() >= 16 {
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
                // Calc marks an active arrow with 0x08 in the short FtLbsData
                // form. Keep that convention on those objects.
                let mask = if u16_at(&self.stream, obj.start + 4 + 48) == 16 {
                    8
                } else {
                    4
                };
                let flags = &mut self.stream[obj.start + 4 + 60];
                *flags = (*flags & !mask) | if active { mask } else { 0 };
            }
        }
        Ok(())
    }

    // Only missing hidden rows need a new row-block layout. On an ordinary
    // populated sheet leave every byte except the hidden bits in place.
    fn filter_rows(&mut self, layout: &stream::Sheet, first: u16, hidden: &[bool]) -> Result<()> {
        const ROW: u16 = 0x208;
        const DB_CELL: u16 = 0xd7;
        let unsupported = || {
            refused(
                RefusalKind::UnsupportedContent,
                "cannot rebuild the XLS filter row blocks",
            )
        };
        let records = &layout.records[layout.dimensions + 1..layout.cells_end];
        let mut absent = hidden.to_vec();
        for r in records.iter().filter(|r| r.kind == ROW) {
            if r.payload(&self.stream).len() < 16 {
                return Err(unsupported());
            }
            let i = usize::from(u16_at(r.payload(&self.stream), 0).wrapping_sub(first));
            if let Some(flag) = absent.get_mut(i) {
                let byte = &mut self.stream[r.start + 16];
                *byte = (*byte & !0x20) | (u8::from(hidden[i]) << 5);
                *flag = false;
            }
        }
        if !absent.contains(&true) {
            return Ok(());
        }
        let header = &layout.records[..layout.dimensions];
        let find = |kind| header.iter().find(|r| r.kind == kind);
        let height = find(0x225).map_or(255, |r| u16_at(r.payload(&self.stream), 2) & 0x7fff);
        let mut staged = Vec::new();
        let mut rows = records.iter().filter(|r| r.kind == ROW).peekable();
        for (i, hide) in absent.into_iter().enumerate() {
            if !hide {
                continue;
            }
            let row = first + i as u16;
            while let Some(r) = rows.next_if(|r| u16_at(r.payload(&self.stream), 0) < row) {
                staged.extend_from_slice(r.bytes(&self.stream));
            }
            crate::writer::biff::write_row(&mut staged, u32::from(row), 0, 0, height, true)?;
        }
        for r in rows.chain(records.iter().filter(|r| !matches!(r.kind, ROW | DB_CELL))) {
            staged.extend_from_slice(r.bytes(&self.stream));
        }
        let index = find(stream::INDEX).ok_or_else(unsupported)?;
        let width = find(0x55).ok_or_else(unsupported)?;
        let dim = layout.records[layout.dimensions];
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
        let end = records.last().map_or(dim.end, |r| r.end);
        stream::splice(&mut self.stream, index.start, end, &bytes)?;
        Ok(())
    }
}
