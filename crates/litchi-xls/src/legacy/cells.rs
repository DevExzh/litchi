//! Cell records of a pre-BIFF8 worksheet.

use super::{Class, Reading, read_f64, read_u16};
use crate::error::{Error, Result};
use crate::writer::book::{Cell, RichText, Value};
use litchi_sheet::formula::ErrorValue;

/// What one stored cell costs the budget beyond its text: the writer's
/// cell, the record written for it and the reader's decoded cell.
pub(super) const CELL_CHARGE: usize = size_of::<Cell>() + 2 * size_of::<crate::Cell>() + 16;

/// The cells of one worksheet, in record order, with the offset of each
/// cell's record.
pub(super) struct CellList {
    cells: Vec<(Cell, usize)>,
    /// Whether the cells arrived ordered by row, then column, without
    /// repeats.
    ordered: bool,
    /// The number of `XF` records known; zero while there are none.
    pub(super) xf_count: usize,
}

impl CellList {
    pub(super) fn new(xf_count: usize) -> Self {
        Self {
            cells: Vec::new(),
            ordered: true,
            xf_count,
        }
    }

    /// Charge and reserve room for `count` more cells.
    pub(super) fn reserve(&mut self, reading: &mut Reading, count: usize) -> Result<()> {
        reading.budget.charge(count.saturating_mul(CELL_CHARGE))?;
        self.cells
            .try_reserve(count)
            .map_err(|_error| Error::Allocation("reading legacy cells"))
    }

    /// Store a cell whose room [`CellList::reserve`] charged. A value that is
    /// not a finite number reads as the `#NUM!` error
    /// ([`Class::NonFiniteNumber`]), a subnormal one or negative zero as zero
    /// ([`Class::SubnormalOrNegativeZero`]), and an
    /// XF index past the table as the default cell format
    /// ([`Class::XfReference`]).
    pub(super) fn push(
        &mut self,
        reading: &mut Reading,
        row: u16,
        column: u16,
        xf: u16,
        mut value: Value,
        offset: usize,
    ) {
        if let Value::Number(number) = value {
            // The high 32 bits hold the sign, the exponent and the top of
            // the fraction: the stored bits of an RK value without its
            // flags.
            let high = u32::try_from(number.to_bits() >> 32).unwrap_or(u32::MAX);
            if !number.is_finite() {
                reading.record(Class::NonFiniteNumber, offset, high);
                value = Value::Error(ErrorValue::Num);
            } else if !number.is_normal() && (number != 0.0 || number.is_sign_negative()) {
                reading.record(Class::SubnormalOrNegativeZero, offset, u32::from(row));
                value = Value::Number(0.0);
            }
        }
        let xf = checked_xf(reading, xf, self.xf_count, offset);
        let (row, column) = (u32::from(row), u32::from(column));
        if let Some((last, _)) = self.cells.last()
            && (last.row, last.column) >= (row, column)
        {
            self.ordered = false;
        }
        self.cells.push((
            Cell {
                row,
                column,
                xf: u32::from(xf),
                value,
                formula: None,
            },
            offset,
        ));
    }

    /// Store one cell, charging its room and text.
    pub(super) fn add(
        &mut self,
        reading: &mut Reading,
        row: u16,
        column: u16,
        xf: u16,
        value: Value,
        offset: usize,
    ) -> Result<()> {
        self.reserve(reading, 1)?;
        self.push(reading, row, column, xf, value, offset);
        Ok(())
    }

    /// The cells ordered by row, then column. Where a position repeats, the
    /// later record wins, as in Excel, and the earlier one is recorded as
    /// [`Class::DuplicateCell`].
    pub(super) fn finish(
        mut self,
        reading: &mut Reading,
        stream: &[u8],
        base: usize,
    ) -> Result<Vec<Cell>> {
        if !self.ordered {
            // Records are read in stream order, so a later record has a
            // larger offset; it sorts first and survives the dedup.
            self.cells.sort_unstable_by_key(|(cell, offset)| {
                (cell.row, cell.column, std::cmp::Reverse(*offset))
            });
            self.cells.dedup_by(|replaced, kept| {
                let repeated = (replaced.0.row, replaced.0.column) == (kept.0.row, kept.0.column);
                if repeated {
                    reading.record(Class::DuplicateCell, replaced.1, 1);
                }
                repeated
            });
        }
        if let Some(audit) = &mut reading.audit {
            for (index, (_, offset)) in self.cells.iter().enumerate() {
                if matches!(read_u16(stream, *offset - base), Some(0x0006 | 0x0406)) {
                    audit
                        .formulas
                        .add(&mut reading.budget, index, *offset, reading.page)?;
                }
            }
        }
        // Drop record offsets with a consuming map so the smaller, equally
        // aligned elements can reuse the source allocation in place.
        let cells = self.cells.into_iter().map(|(cell, _)| cell).collect();
        Ok(cells)
    }
}

/// `xf`, or the default cell format (XF 15, or 0 in a table of 15 or fewer)
/// when it is past a table of `count` XFs, recorded as
/// [`Class::XfReference`] against the record at `offset`. Nothing is checked
/// while no XF is known.
pub(super) fn checked_xf(reading: &mut Reading, xf: u16, count: usize, offset: usize) -> u16 {
    if count == 0 || usize::from(xf) < count {
        return xf;
    }
    reading.record(Class::XfReference, offset, u32::from(xf));
    if count > 15 { 15 } else { 0 }
}

/// A cell's position and XF index: the first six bytes of every cell
/// record.
pub(super) fn position(data: &[u8]) -> Option<(u16, u16, u16)> {
    Some((read_u16(data, 0)?, read_u16(data, 2)?, read_u16(data, 4)?))
}

/// The number an `RK` value encodes.
pub(super) fn rk(raw: u32) -> f64 {
    crate::utils::rk_to_f64(raw)
}

/// A `BOOLERR` value: a logical value or an error code.
pub(super) fn bool_or_error(value: u8, is_error: u8) -> Option<Value> {
    if is_error == 0 {
        return Some(Value::Bool(value != 0));
    }
    ErrorValue::from_code(value).map(Value::Error)
}

/// A text value.
pub(super) fn text(value: String) -> Value {
    Value::Text(RichText::plain(value))
}

/// The cached result of a `FORMULA` record (`num` at byte 6), or `None`
/// when a `STRING` record carries it. A malformed result is an error code.
pub(super) fn formula_result(data: &[u8]) -> Option<Option<Value>> {
    let bytes = data.get(6..14)?;
    if bytes[6..8] != [0xFF, 0xFF] {
        return Some(Some(Value::Number(read_f64(data, 6)?)));
    }
    Some(match bytes[0] {
        0x00 => None,
        0x01 => Some(Value::Bool(bytes[2] != 0)),
        0x02 => Some(ErrorValue::from_code(bytes[2]).map_or(Value::Blank, Value::Error)),
        _ => Some(text(String::new())),
    })
}
