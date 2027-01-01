//! Structured references that name the columns of a table by position.

use super::columns::refused;
use crate::formula::{Parser, TableColumns, Token, ptg_types};
use crate::package::error::Result;
use crate::raw::{Cursor, Kind, Limits, Records, kind};
use std::ops::Range;

/// The tokens of a formula and the data that belongs to them.
type Formula = [Range<usize>; 2];

/// Where the formulas of a record are; none for a record without any.
pub(crate) fn formulas(record: Kind, payload: &[u8], limits: Limits) -> Result<Vec<Formula>> {
    let mut cursor = Cursor::new(payload, "formula record", limits);
    let mut count = 1;
    let mut future = false;
    match record {
        kind::FMLA_NUM => cursor.skip(18)?,
        kind::FMLA_BOOL | kind::FMLA_ERROR => cursor.skip(11)?,
        kind::FMLA_STRING => {
            cursor.skip(8)?;
            skip_items(&mut cursor, 2)?;
            cursor.skip(2)?;
        },
        kind::ARR_FMLA => cursor.skip(17)?,
        kind::SHR_FMLA => cursor.skip(16)?,
        kind::LIST_CC_FMLA | kind::LIST_TR_FMLA => cursor.skip(1)?,
        kind::NAME => {
            cursor.skip(9)?;
            skip_items(&mut cursor, 2)?;
        },
        kind::D_VAL => {
            cursor.skip(4)?;
            skip_items(&mut cursor, 16)?;
            for _ in 0..4 {
                skip_items(&mut cursor, 2)?;
            }
            count = 2;
        },
        kind::BEGIN_CF_RULE => {
            cursor.skip(30)?;
            count = 0;
            for _ in 0..3 {
                count += u32::from(cursor.read_u32()? != 0);
            }
            skip_items(&mut cursor, 2)?;
        },
        kind::CFVO => {
            cursor.skip(20)?;
            count = u32::from(cursor.read_u32()? != 0);
        },
        kind::D_VAL14
        | kind::BEGIN_CF_RULE14
        | kind::CFVO14
        | kind::BEGIN_SPARKLINE_GROUP
        | kind::SPARKLINE => {
            // FRTHeader ([MS-XLSB] 2.5.61): ranges, then formulas.
            future = true;
            let flags = cursor.read_u32()?;
            if flags & 1 != 0 {
                return Err(refused("a formula cannot be read"));
            }
            if flags & 2 != 0 {
                for _ in 0..cursor.read_u32()? {
                    cursor.skip(4)?;
                    skip_items(&mut cursor, 16)?;
                }
            }
            count = if flags & 4 != 0 {
                cursor.read_u32()?
            } else {
                0
            };
        },
        _ => count = 0,
    }
    let mut found = Vec::new();
    for _ in 0..count {
        // Newer records put both lengths first.
        if future {
            cursor.skip(4)?;
        }
        let tokens = cursor.read_u32()? as usize;
        let mut extra = if future {
            cursor.read_u32()? as usize
        } else {
            0
        };
        let start = cursor.position();
        cursor.skip(tokens)?;
        if !future {
            extra = cursor.read_u32()? as usize;
        }
        let from = cursor.position();
        cursor.skip(extra)?;
        found.push([start..start + tokens, from..from + extra]);
    }
    Ok(found)
}

/// Skip a counted list of items or characters, which may be absent.
fn skip_items(cursor: &mut Cursor<'_>, size: usize) -> Result<()> {
    let count = cursor.read_u32()?;
    if count != u32::MAX {
        cursor.skip((count as usize).saturating_mul(size))?;
    }
    Ok(())
}

/// Renumber the columns in the references to the table `id`. `None` when
/// nothing changes; an error when a column has no new place or a formula
/// cannot be read.
pub(super) fn follow(
    data: &[u8],
    id: u32,
    places: &[Option<u16>],
    limits: Limits,
) -> Result<Option<Vec<u8>>> {
    rewrite(data, limits, Change::Columns { id, places })
}

enum Change<'a> {
    Columns { id: u32, places: &'a [Option<u16>] },
    Removed(&'a std::collections::HashSet<u32>),
}

/// Excel retains the XTI, column numbers and result class of a deleted
/// table operand. The invalid flag and table ID change in place.
pub(crate) fn invalidate_tables(
    data: &[u8],
    ids: &std::collections::HashSet<u32>,
    limits: Limits,
) -> Result<Option<Vec<u8>>> {
    rewrite(data, limits, Change::Removed(ids))
}

fn rewrite(data: &[u8], limits: Limits, change: Change<'_>) -> Result<Option<Vec<u8>>> {
    let mut out: Option<Vec<u8>> = None;
    let mut records = Records::new(data, limits);
    while let Some(record) = records.next() {
        let record = record?;
        let payload = record.payload();
        if matches!(change, Change::Removed(_))
            && !matches!(
                record.kind(),
                kind::NAME
                    | kind::ARR_FMLA
                    | kind::SHR_FMLA
                    | kind::FMLA_NUM
                    | kind::FMLA_BOOL
                    | kind::FMLA_STRING
                    | kind::FMLA_ERROR
                    | kind::LIST_CC_FMLA
                    | kind::LIST_TR_FMLA
            )
        {
            continue;
        }
        let base = records.offset() - payload.len();
        let found = formulas(record.kind(), payload, limits)
            .map_err(|_error| refused("a formula cannot be read"))?;
        for [tokens, extra] in found {
            let body = &payload[tokens.clone()];
            // PtgExp and PtgTbl stand for a shared or array formula or a data
            // table, which has its own record.
            if matches!(
                body.first(),
                Some(&(ptg_types::PTG_EXP | ptg_types::PTG_TBL))
            ) {
                continue;
            }
            // The base cell only matters for the value of relative references.
            let parsed = Parser::with_base_cell_and_extra(body, &payload[extra], 0, 0, limits)
                .parse_spanned()
                .map_err(|_error| refused("a formula cannot be read"))?;
            for (token, span) in parsed {
                if matches!(token, Token::Unknown(_)) {
                    return Err(refused("a formula cannot be read"));
                }
                let Token::TableReference(reference) = token else {
                    continue;
                };
                let Some(table_id) = reference.list_index else {
                    continue;
                };
                let places = match change {
                    Change::Removed(ids) => {
                        if ids.contains(&table_id) {
                            let at = base + tokens.start + span.start;
                            let bytes = out.get_or_insert_with(|| data.to_vec());
                            bytes[at + 5] |= 0x10;
                            bytes[at + 6..at + 10].copy_from_slice(&u32::MAX.to_le_bytes());
                        }
                        continue;
                    },
                    Change::Columns { id, places } if id == table_id => places,
                    Change::Columns { .. } => continue,
                };
                let (first, last) = match reference.columns {
                    Some(TableColumns::One(column)) => (column, column),
                    Some(TableColumns::Range { first, last }) => (first, last),
                    Some(TableColumns::All) | None => continue,
                };
                // PtgList ([MS-XLSB] 2.5.98.52) ends with the two columns. A
                // reference to one column repeats it.
                let at = base + tokens.start + span.end - 4;
                for (at, old) in [(at, first), (at + 2, last)] {
                    let new = (places.get(usize::from(old)).copied().flatten())
                        .ok_or_else(|| refused("a formula names a column that leaves the table"))?;
                    if new != old {
                        out.get_or_insert_with(|| data.to_vec())[at..at + 2]
                            .copy_from_slice(&new.to_le_bytes());
                    }
                }
            }
        }
    }
    Ok(out)
}

/// Whether a text names columns of a table, as in `Sales[Price]`.
pub(crate) fn is_named(text: &[u8], table: &str) -> bool {
    text.windows(table.len() + 1).any(|part| {
        part.last() == Some(&b'[') && part[..table.len()].eq_ignore_ascii_case(table.as_bytes())
    })
}

#[cfg(test)]
mod tests;
