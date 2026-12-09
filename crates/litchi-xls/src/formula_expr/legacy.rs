//! Translation of scalar pre-BIFF8 formula tokens into the BIFF8 writer's expressions.

use super::{CellRef, DecodeError, Decoder, Expr, SheetScope, Target, area_target};
use crate::upgrade::Change;

pub(crate) struct Untranslated(pub(crate) Change);

impl From<DecodeError> for Untranslated {
    fn from(_: DecodeError) -> Self {
        Self(Change::FormulaText)
    }
}

pub(crate) fn decode(
    tokens: &[u8],
    page: litchi_codepage::Mbcs,
    origin: (u32, u32),
    shared: bool,
    scope: impl Fn(u16, u16) -> Option<SheetScope>,
) -> Result<Expr, Untranslated> {
    let mut decoder = Decoder {
        data: tokens,
        position: 0,
        extra: &[],
        extra_position: 0,
        stack: Vec::new(),
        origin,
        context: None,
    };
    // Bound nesting before an expression reaches recursive writer operations.
    for _ in 0..128 {
        if decoder.position == tokens.len() && decoder.stack.len() == 1 {
            return Ok(decoder.pop()?);
        }
        let op = decoder.byte()?;
        match op {
            0x03..=0x16 | 0x19 | 0x1c..=0x1f => decoder.base(op)?,
            0x17 => {
                let length = usize::from(decoder.byte()?);
                let text = tokens
                    .get(decoder.position..decoder.position + length)
                    .ok_or(DecodeError::Invalid)?;
                let text = page.decode(text).map_err(|_| DecodeError::Invalid)?;
                decoder.skip(length)?;
                decoder.push(Expr::Text(text.into_owned()))?;
            },
            0x21 | 0x41 | 0x61 | 0x22 | 0x42 | 0x62 => {
                let at = decoder.position + usize::from(op & 0x1f == 2);
                let index = tokens.get(at..at + 2).ok_or(DecodeError::Invalid)?;
                if matches!(
                    u16::from_le_bytes([index[0], index[1]]),
                    0xff | 0x8000..=0xffff
                ) {
                    return Err(Untranslated(Change::FormulaText));
                }
                decoder.classified(op)?;
            },
            0x23 | 0x43 | 0x63 | 0x39 | 0x59 | 0x79 => {
                return Err(Untranslated(Change::FormulaName));
            },
            op if op < 0x80
                && matches!((op & 0x1f) | 0x20, 0x24 | 0x25 | 0x2c | 0x2d | 0x3a | 0x3b) =>
            {
                let base = (op & 0x1f) | 0x20;
                let scope = if matches!(base, 0x3a | 0x3b) {
                    // BIFF5 stores an extern-sheet selector, eight reserved bytes and
                    // two source BOUNDSHEET indices. Only negative selectors are internal.
                    if decoder.u16()? & 0x8000 == 0 {
                        return Err(Untranslated(Change::FormulaExternal));
                    }
                    decoder.skip(8)?;
                    scope(decoder.u16()?, decoder.u16()?)
                        .ok_or(Untranslated(Change::FormulaExternal))?
                } else {
                    SheetScope::Local
                };
                let first_row = decoder.u16()?;
                let last_row = if matches!(base, 0x25 | 0x2d | 0x3b) {
                    Some(decoder.u16()?)
                } else {
                    None
                };
                let relative = shared && matches!(base, 0x2c | 0x2d);
                let cell = |row: u16, col: u8| {
                    let r = u32::from(row & 0x3fff);
                    let c = u32::from(col);
                    CellRef::new(
                        if relative && row & 0x8000 != 0 {
                            (origin.0 + r) & 0x3fff
                        } else {
                            r
                        },
                        if relative && row & 0x4000 != 0 {
                            (origin.1 + c) & 0xff
                        } else {
                            c
                        },
                        row & 0x8000 == 0,
                        row & 0x4000 == 0,
                    )
                };
                let first = cell(first_row, decoder.byte()?);
                let target = if let Some(row) = last_row {
                    let last = cell(row, decoder.byte()?);
                    if first.row == 0
                        && last.row == 0x3fff
                        && first.row_absolute == last.row_absolute
                    {
                        Target::Columns(first, last)
                    } else {
                        area_target(first, last)
                    }
                } else {
                    Target::Cell(first)
                };
                decoder.push_reference(scope, target)?;
            },
            _ => return Err(Untranslated(Change::FormulaText)),
        }
    }
    Err(Untranslated(Change::FormulaText))
}
