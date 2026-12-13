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
        rule_offsets: false,
        data: tokens,
        position: 0,
        extra: &[],
        extra_position: 0,
        stack: Vec::new(),
        origin,
        context: None,
    };
    let mut depths = Vec::new();
    while decoder.position < tokens.len() {
        let op = decoder.byte()?;
        match op {
            0x03..=0x16 | 0x1c..=0x1f => decoder.base(op)?,
            0x19 => {
                let flags = *tokens.get(decoder.position).ok_or(DecodeError::Invalid)?;
                if flags & 0x20 != 0 {
                    return Err(Untranslated(Change::MacroFormula));
                }
                if !matches!(flags, 0x00 | 0x01 | 0x02 | 0x04 | 0x08 | 0x10 | 0x40 | 0x41) {
                    return Err(Untranslated(Change::FormulaText));
                }
                decoder.attribute()?;
                if flags != 0x10 {
                    continue;
                }
            },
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
                let index = u16::from_le_bytes([index[0], index[1]]);
                if index == 0xff {
                    return Err(Untranslated(Change::FormulaName));
                }
                // The worksheet and Excel 4.0 macro functions share the Ftab index space.
                // Admit worksheet functions only, including when a producer puts a macro
                // function in an ordinary worksheet rather than a macro sheet.
                if !worksheet_function(index) {
                    let change = if index & 0x8000 != 0
                        || super::functions::biff8_by_index(index).is_some()
                    {
                        Change::MacroFormula
                    } else {
                        Change::FormulaText
                    };
                    return Err(Untranslated(change));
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
                let relative = matches!(base, 0x2c | 0x2d);
                if relative && !shared {
                    return Err(Untranslated(Change::FormulaText));
                }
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
        // Every token that reaches here replaced its operands with one node.
        let kept = decoder
            .stack
            .len()
            .checked_sub(1)
            .ok_or(DecodeError::Invalid)?;
        let depth = 1 + depths.drain(kept..).max().unwrap_or(0);
        if depth > super::MAX_EXPRESSION_DEPTH {
            return Err(Untranslated(Change::FormulaText));
        }
        depths.push(depth);
    }
    if decoder.stack.len() == 1 {
        Ok(decoder.pop()?)
    } else {
        Err(Untranslated(Change::FormulaText))
    }
}

fn worksheet_function(index: u16) -> bool {
    matches!(index,
        0..=52 | 56..=78 | 82..=83 | 86 | 97..=102 | 105 | 109 | 111..=121 |
        124..=131 | 140..=144 | 148 | 162..=165 | 167..=169 | 183..=184 | 189..=190 |
        193..=199 | 204..=216 | 219..=222 | 227..=235 | 244 | 247 | 252 | 261 |
        269..=332 | 336..=337 | 342..=347 | 350..=354 | 358..=367
    )
}
