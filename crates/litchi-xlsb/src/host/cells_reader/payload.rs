//! Shared worksheet record validation for the grid and sequential cell reader.

use crate::formula::FormulaStreams;
use crate::leniency::{
    CachedNumber, Leniency, ReservedFieldDefect, Tolerance, ToleranceReport, ValueEncodingDefect,
};
use crate::package::cell::CellHeader;
use crate::package::error::{Error, Result};
use crate::package::records::decode_string_with;
use crate::package::shared_strings::SharedString;
use crate::raw::{Cursor, Kind, Limits, kind};
use litchi_core::binary;
use litchi_core::sheet::CellValue;

use super::{semantic, validation};

/// A cached scalar has no expression or array range. Keep it compact while
/// ordering a row and allocate error text only for delivered cells.
pub(crate) enum Scalar {
    Empty,
    Rk(f64),
    Float(f64),
    Bool(bool),
    String(String),
    Error(&'static str),
}

impl From<Scalar> for CellValue {
    #[inline(always)]
    fn from(value: Scalar) -> Self {
        match value {
            Scalar::Empty => Self::Empty,
            Scalar::Rk(number) => semantic::cell_value_from_number(number),
            Scalar::Float(number) => Self::Float(number),
            Scalar::Bool(bit) => Self::Bool(bit),
            Scalar::String(text) => Self::String(text),
            Scalar::Error(text) => Self::Error(text.to_owned()),
        }
    }
}

/// A checked cell borrows its formula streams from the current record window.
pub(crate) enum CellContent<'a> {
    Scalar(Scalar),
    Shared(u32),
    Rich(SharedString),
    Formula {
        cached_value: Scalar,
        flags: u16,
        streams: FormulaStreams<'a>,
    },
}

fn require(data: &[u8], expected: usize) -> Result<()> {
    if data.len() < expected {
        return Err(Error::InvalidLength {
            expected,
            found: data.len(),
        });
    }
    Ok(())
}

/// Check the scan's string budget before buffering the index. Deferring
/// this check until delivery would let a break on an earlier cell hide it.
#[inline]
pub(super) fn check_shared_units(
    strings: &[SharedString],
    index: u32,
    limits: Limits,
) -> Result<()> {
    let Some(string) = strings.get(index as usize) else {
        // Missing entries project to an error value.
        return Ok(());
    };
    // UTF-8 length bounds the UTF-16 count from above.
    if string.text.len() > limits.string_units() {
        let units = string.text.encode_utf16().count();
        if units > limits.string_units() {
            return Err(Error::limit(
                crate::workbook::LimitKind::IndexedStringUnits,
                units,
                limits.string_units(),
            ));
        }
    }
    Ok(())
}

pub(crate) fn shared_value(strings: &[SharedString], index: u32) -> Result<CellValue> {
    let Some(string) = strings.get(index as usize) else {
        return Ok(CellValue::Error("Invalid SST index".to_owned()));
    };
    let mut text = String::new();
    text.try_reserve_exact(string.text.len())
        .map_err(|source| Error::Allocation {
            resource: "worksheet shared-string value",
            source,
        })?;
    text.push_str(&string.text);
    Ok(CellValue::String(text))
}

#[inline(always)]
pub(crate) fn decode_cell<'a>(
    typ: Kind,
    data: &'a [u8],
    row: u32,
    cell_xf_count: usize,
    limits: Limits,
    leniency: Leniency,
    report: &mut ToleranceReport,
) -> Result<(CellHeader, CellContent<'a>)> {
    let mut tolerance = Tolerance::recording_with(report, leniency);
    let header =
        validation::decode_cell_header_with(data, cell_xf_count, typ, row, tolerance.reborrow())?;
    let (value, used) = match typ {
        kind::CELL_BLANK => (Scalar::Empty, 8),
        kind::CELL_RK => {
            require(data, 12)?;
            let mut cursor = Cursor::new(&data[8..], "BrtCellRk", limits);
            let value = Scalar::Rk(cursor.read_rk()?);
            (value, 12)
        },
        kind::CELL_ISST => {
            require(data, 12)?;
            let index = binary::read_u32_le_at(data, 8)?;
            trailing(&mut tolerance, typ, row, data.len(), 12)?;
            return Ok((header, CellContent::Shared(index)));
        },
        kind::CELL_R_STRING => {
            require(data, 9)?;
            let rich = SharedString::parse_with(&data[8..], &mut tolerance, typ, row, limits)?;
            return Ok((header, CellContent::Rich(rich)));
        },
        kind::CELL_REAL | kind::FMLA_NUM => {
            require(data, if typ == kind::FMLA_NUM { 18 } else { 16 })?;
            let number = binary::read_f64_le_at(data, 8)?;
            let cached = if leniency.tolerates_cached_numbers() {
                match tolerance.cached_number(number, typ, row, || {
                    Error::InvalidFormat("non-normal cached number")
                })? {
                    CachedNumber::Number(value) => Scalar::Float(value),
                    CachedNumber::NumError => Scalar::Error("#NUM!"),
                }
            } else {
                Scalar::Float(number)
            };
            (cached, 16)
        },
        kind::CELL_BOOL | kind::FMLA_BOOL => {
            require(data, if typ == kind::FMLA_BOOL { 11 } else { 9 })?;
            let mut cursor = Cursor::new(&data[8..], "BrtCellBool", limits);
            let value = tolerance.read_bool8(&mut cursor, typ, row)?;
            (Scalar::Bool(value), 9)
        },
        kind::CELL_ERROR | kind::FMLA_ERROR => {
            require(data, if typ == kind::FMLA_ERROR { 11 } else { 9 })?;
            let text = semantic::error_text(data[8]);
            if text == semantic::UNKNOWN_ERROR_TEXT {
                tolerance.tolerate(
                    ValueEncodingDefect::ErrorCode,
                    typ,
                    row,
                    u32::from(data[8]),
                    || Error::InvalidFormat("invalid BErr value"),
                )?;
            }
            (Scalar::Error(text), 9)
        },
        kind::CELL_ST | kind::FMLA_STRING => {
            require(data, 12)?;
            let (text, consumed) =
                decode_string_with(&data[8..], &mut tolerance, typ, row, limits)?;
            (Scalar::String(text), 8 + consumed)
        },
        _ => return Err(Error::InvalidRecordType(typ.get())),
    };

    if matches!(
        typ,
        kind::FMLA_NUM | kind::FMLA_BOOL | kind::FMLA_ERROR | kind::FMLA_STRING
    ) {
        let formula_start = used
            .checked_add(2)
            .ok_or(Error::InvalidFormula("formula record offset overflow"))?;
        require(data, formula_start)?;
        let flags = binary::read_u16_le_at(data, used)?;
        // MS-XLSB 2.5.97.3 GrbitFmla defines only fAlwaysCalc.
        const DEFINED: u16 = 0x0002;
        if flags & !DEFINED != 0 {
            tolerance.tolerate(
                ReservedFieldDefect::FormulaFlags,
                typ,
                row,
                u32::from(flags & !DEFINED),
                || Error::InvalidFormula("invalid GrbitFmla flags"),
            )?;
        }
        let bytes = &data[formula_start..];
        let (streams, consumed) = FormulaStreams::parse(bytes, limits)?;
        tolerance.tolerate_trailing(typ, row, bytes.len() - consumed, || {
            Error::InvalidFormula("formula record has trailing bytes")
        })?;
        return Ok((
            header,
            CellContent::Formula {
                // A formula marked for recalculation stores an empty
                // string in place of an absent BIFF12 result.
                cached_value: if flags & DEFINED != 0
                    && matches!(&value, Scalar::String(s) if s.is_empty())
                {
                    Scalar::Empty
                } else {
                    value
                },
                streams,
                flags: flags & DEFINED,
            },
        ));
    }
    trailing(&mut tolerance, typ, row, data.len(), used)?;
    Ok((header, CellContent::Scalar(value)))
}

#[inline]
fn trailing(
    tolerance: &mut Tolerance<'_>,
    typ: Kind,
    row: u32,
    found: usize,
    expected: usize,
) -> Result<()> {
    tolerance.tolerate_trailing(typ, row, found - expected, || Error::InvalidLength {
        expected,
        found,
    })
}
