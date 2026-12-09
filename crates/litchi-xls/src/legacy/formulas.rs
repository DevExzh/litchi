//! Resolve source sheet and shared-formula indices after the sheet catalog is complete.

use super::{Budget, Class, Reading, read_u16, reserve_one};
use crate::error::Result;
use crate::records::BiffVersion;
use crate::writer::book::{Book, Formula, FormulaKind};
use litchi_codepage::Mbcs;
use litchi_sheet::formula::{Expr, SheetScope};
use std::collections::HashMap;

struct Pending {
    sheet: usize,
    cell: usize,
    offset: usize,
    page: Mbcs,
}

struct SharedDefinition<'a> {
    tokens: Option<&'a [u8]>,
    /// The SHRFMLA offset until the first member that can only keep its cache.
    unreported_offset: Option<usize>,
}

#[derive(Default)]
pub(crate) struct Formulas {
    placeholders: Vec<usize>,
    pending: Vec<Pending>,
    sheet: usize,
}

impl Formulas {
    pub(super) fn placeholder(&mut self, budget: &mut Budget, sheet: usize) -> Result<()> {
        reserve_one(
            budget,
            &mut self.placeholders,
            "tracking placeholder worksheets",
        )?;
        self.placeholders.push(sheet);
        Ok(())
    }

    pub(super) fn start_sheet(&mut self, sheet: usize) -> usize {
        self.sheet = sheet;
        self.pending.len()
    }

    pub(super) fn discard_sheet(&mut self, start: usize) {
        self.pending.truncate(start);
    }

    pub(super) fn add(
        &mut self,
        budget: &mut Budget,
        cell: usize,
        offset: usize,
        page: Mbcs,
    ) -> Result<()> {
        reserve_one(budget, &mut self.pending, "tracking legacy formula cells")?;
        self.pending.push(Pending {
            sheet: self.sheet,
            cell,
            offset,
            page,
        });
        Ok(())
    }
}

fn record(stream: &[u8], offset: usize) -> Option<(u16, &[u8])> {
    let header = stream.get(offset..)?;
    let length = usize::from(read_u16(header, 2)?);
    Some((read_u16(header, 0)?, header.get(4..4 + length)?))
}

fn tokens(data: &[u8], length_at: usize) -> Option<&[u8]> {
    let length = usize::from(read_u16(data, length_at)?);
    data.get(length_at + 2..length_at + 2 + length)
}

fn anchor(rgce: &[u8]) -> Option<(u32, u32)> {
    if rgce.len() != 5 || rgce[0] != 1 {
        return None;
    }
    Some((u32::from(read_u16(rgce, 1)?), u32::from(read_u16(rgce, 3)?)))
}

pub(super) fn translate(
    reading: &mut Reading,
    book: &mut Book,
    stream: &[u8],
    sheet_indices: &[Option<usize>],
) -> Result<()> {
    let Some(audit) = &mut reading.audit else {
        return Ok(());
    };
    let Formulas {
        pending,
        placeholders,
        ..
    } = std::mem::take(&mut audit.formulas);
    let biff5 = reading.version == BiffVersion::Biff5;
    let length_at = if biff5 { 20 } else { 16 };
    let mut shared = HashMap::new();
    if biff5 {
        for f in &pending {
            let Some((_, data)) = record(stream, f.offset) else {
                continue;
            };
            let cell = &book.sheets[f.sheet].cells[f.cell];
            let offset = f.offset + 4 + data.len();
            if tokens(data, length_at).and_then(anchor) == Some((cell.row, cell.column))
                && let Some((0x04bc, definition)) = record(stream, offset)
            {
                reading.budget.charge(64)?;
                shared.insert(
                    (f.sheet, cell.row, cell.column),
                    SharedDefinition {
                        tokens: tokens(definition, 8),
                        unreported_offset: Some(offset),
                    },
                );
            }
        }
    }
    for f in pending {
        let cell = &book.sheets[f.sheet].cells[f.cell];
        let pos = (cell.row, cell.column);
        let raw = record(stream, f.offset).and_then(|(_, data)| tokens(data, length_at));
        let group = raw.and_then(anchor);
        let definition = group.and_then(|(row, col)| shared.get_mut(&(f.sheet, row, col)));
        let body = match group {
            Some(_) => definition.as_deref().and_then(|d| d.tokens),
            None => raw,
        };
        let scope = |first: u16, last: u16| {
            if !biff5 {
                return None;
            }
            let a = sheet_indices.get(usize::from(first)).copied().flatten()?;
            let b = sheet_indices.get(usize::from(last)).copied().flatten()?;
            // Refuse a span that crosses a sheet omitted from the output.
            if b.checked_sub(a)? != usize::from(last.checked_sub(first)?) {
                return None;
            }
            // A replacement tab has no source grid. Formulas that use it retain their cache.
            let next = placeholders.partition_point(|&index| index < a);
            if placeholders.get(next).is_some_and(|&index| index <= b) {
                return None;
            }
            let first_name = book.sheets.get(a)?.name.clone();
            Some(if a == b {
                SheetScope::Sheet(first_name)
            } else {
                SheetScope::Span(first_name, book.sheets.get(b)?.name.clone())
            })
        };
        let decoded =
            if let Some(body) = body.filter(|t| t.len() <= crate::formula_expr::MAX_TOKEN_BYTES) {
                // Charge the expression tree and its writer copy before either is allocated.
                reading
                    .budget
                    .charge(body.len().saturating_mul(2 * size_of::<Expr>() + 16))?;
                crate::formula_expr::legacy::decode(body, f.page, pos, group.is_some(), scope)
                    .map_err(|change| change.0)
            } else {
                Err(Class::FormulaText)
            };
        match decoded {
            Ok(expr) => {
                book.sheets[f.sheet].cells[f.cell].formula = Some(Box::new(Formula {
                    expr,
                    kind: FormulaKind::Normal,
                }))
            },
            Err(change) => {
                reading.note(change, f.offset)?;
                if let Some(offset) = definition.and_then(|d| d.unreported_offset.take()) {
                    reading.note(Class::SharedFormula, offset)?;
                }
            },
        }
    }
    reading.end_substream();
    Ok(())
}
