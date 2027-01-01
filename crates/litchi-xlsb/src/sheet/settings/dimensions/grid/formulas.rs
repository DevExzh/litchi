//! Patch only the address fields of parser-validated formula tokens.

use super::effect::{Name, SINGLE, future};
use super::results::Effects;
use super::{Action, Result, Shift, get, kind, put, refused};
use crate::formula::{Parser, Token, ptg_types};
use crate::package::formula::SupportingLink;
use crate::raw::Kind;
use crate::sheet::settings::table::references::formulas;
use litchi_core::binary::read_u16_le_at;

/// What became of a referenced cell or area.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Place {
    /// It holds the same cells in the same order.
    Kept,
    /// Lines were added, removed or reordered inside it.
    Resized,
    /// All of it was deleted.
    Gone,
}

/// How a formula token reads the edited worksheet.
#[derive(Clone, Copy)]
pub(super) struct Use {
    pub(super) applies: bool,
    /// Its address or that of a part of it changes.
    pub(super) moved: bool,
    /// It stands for an area.
    pub(super) area: bool,
    /// An area that gives one value, chosen by the position of the formula.
    pub(super) picks: bool,
    pub(super) place: Place,
    /// The first and last line before the edit.
    pub(super) lines: (u32, u32),
}

fn unsupported() -> crate::package::error::Error {
    refused("cannot safely shift this worksheet formula or defined name")
}

impl Shift<'_> {
    pub(super) fn applies(&self, index: u16, local: Option<bool>) -> Result<bool> {
        let xti = self
            .context
            .external_sheets
            .get(usize::from(index))
            .ok_or_else(unsupported)?;
        match self
            .context
            .supporting_links
            .get(xti.external_link as usize)
        {
            Some(SupportingLink::SameSheet) => local.ok_or_else(unsupported),
            Some(SupportingLink::ExternalWorkbook(_)) => Ok(false),
            Some(SupportingLink::SelfWorkbook) => {
                let (a, b) = (xti.first_sheet, xti.last_sheet);
                let sheet = i32::try_from(self.sheet).map_err(|_error| unsupported())?;
                if a != b && (a.min(b)..=a.max(b)).contains(&sheet) {
                    return Err(refused(
                        "cannot shift one sheet of a multi-sheet formula reference",
                    ));
                }
                Ok(a == sheet)
            },
            _ => Err(unsupported()),
        }
    }

    // A relative offset remains valid if all members and every referenced
    // line undergo the same translation. Otherwise expand before shifting,
    // including when offsets wrap around the worksheet boundary.
    fn together(&self, data: &[u8], loc: usize, cols: usize, area: bool) -> Result<bool> {
        let axis = if self.rows { 0 } else { 8 };
        let first = get(data, axis)?;
        let last = get(data, axis + 4)?;
        if first > last || last >= self.limit() {
            return Ok(false);
        }
        let (mut low, mut high) = (first, last);
        for i in 0..=usize::from(area) {
            let col = read_u16_le_at(data, cols + 2 * i)?;
            let (offset, relative) = if self.rows {
                (get(data, loc + 4 * i)?, col & 0x8000 != 0)
            } else {
                (u32::from(col & 0x3fff), col & 0x4000 != 0)
            };
            let start = if relative {
                first.wrapping_add(offset) % self.limit()
            } else {
                // Mixed endpoints need a separate edit of the absolute one.
                if self.point(offset)? != offset {
                    return Ok(false);
                }
                offset
            };
            low = low.min(start);
            high = high.max(if relative {
                start + (last - first)
            } else {
                start
            });
        }
        if high >= self.limit()
            || matches!(self.action, Action::Move(_) if low < high && (low..=high).contains(&self.at))
        {
            return Ok(false);
        }
        Ok(self
            .interval(low, high)?
            .is_some_and(|(a, b)| b < self.limit() && b - a == high - low))
    }

    /// Shift the references of a record. `still` tells that the cell with the
    /// formula keeps its address. Returns what that does to its formula.
    pub(super) fn formulas(
        &self,
        k: Kind,
        data: &mut [u8],
        local: bool,
        still: bool,
        effects: &Effects,
    ) -> Result<Name> {
        let mut affected = Name::default();
        let scope = if k == kind::NAME {
            let sheet = get(data, 5)?;
            (sheet != u32::MAX).then_some(sheet as usize == self.sheet)
        } else {
            Some(local)
        };
        for [tokens, extra] in formulas(k, data, self.limits)? {
            let body = &data[tokens.clone()];
            if body.is_empty() {
                continue;
            }
            if body[0] == ptg_types::PTG_EXP {
                if tokens.len() != 5 || extra.len() != 4 {
                    return Err(unsupported());
                }
                affected.group = true;
                if local {
                    let offset = if self.rows {
                        tokens.start + 1
                    } else {
                        extra.start
                    };
                    put(data, offset, self.point(get(data, offset)?)?)?;
                }
                continue;
            }
            let parsed = Parser::with_base_cell_and_extra(body, &data[extra], 0, 0, self.limits)
                .parse_spanned()
                .map_err(|_error| unsupported())?;
            let mut uses = Vec::with_capacity(parsed.len());
            let single = parsed
                .iter()
                .any(|(token, _)| future(self.context, token) == Some(SINGLE));
            for (token, span) in &parsed {
                let class = data[tokens.start + span.start] & 0x60;
                uses.push(self.outline(token, class == 0x40 || single, effects));
                let (area, xti) = match token {
                    Token::CellRef { .. } => (false, None),
                    Token::AreaRef { .. } => (true, None),
                    Token::CellRef3d { sheet_index, .. } => (false, Some(*sheet_index)),
                    Token::AreaRef3d { sheet_index, .. } => (true, Some(*sheet_index)),
                    Token::Memory { cached_ranges, .. } if !cached_ranges.is_empty() => {
                        return Err(unsupported());
                    },
                    Token::Unknown(_) => return Err(unsupported()),
                    Token::Number(_)
                    | Token::String(_)
                    | Token::Bool(_)
                    | Token::Error(_)
                    | Token::Int(_)
                    | Token::MissingArg
                    | Token::Parenthesis
                    | Token::Attribute(_)
                    | Token::Array { .. }
                    | Token::Memory { .. }
                    | Token::ReferenceError { .. }
                    | Token::BinaryOp(_)
                    | Token::UnaryOp(_)
                    | Token::Function { .. }
                    | Token::Name(_)
                    | Token::ExternalName { .. }
                    | Token::TableReference(_)
                    | Token::PivotName(_) => continue,
                };
                let applies = match xti {
                    Some(i) => self.applies(i, scope)?,
                    None => scope.ok_or_else(unsupported)?,
                };
                let start = tokens.start + span.start;
                let loc = start + if xti.is_some() { 3 } else { 1 };
                let cols = loc + if area { 8 } else { 4 };
                let flag = if self.rows { 0x8000 } else { 0x4000 };
                let relative = (read_u16_le_at(data, cols)? & flag != 0)
                    || (area && read_u16_le_at(data, cols + 2)? & flag != 0);
                // Offsets in shared formulas and rules belong to a base cell.
                // Moving only the base or only some dependents needs rebasing.
                // Calculated columns and totals use ordinary PtgRef and
                // PtgArea coordinates even when their relative bits are set.
                // Only PtgRefN and PtgAreaN there use offsets from a base.
                if relative
                    && (applies || local)
                    && (matches!(data[start] & 0x1f, 12 | 13)
                        || matches!(
                            k,
                            kind::NAME
                                | kind::D_VAL
                                | kind::BEGIN_CF_RULE
                                | kind::CFVO
                                | kind::SHR_FMLA
                        ))
                {
                    if k == kind::SHR_FMLA
                        && local
                        && matches!(data[start] & 0x1f, 12 | 13)
                        && self.together(data, loc, cols, area)?
                    {
                        if let Some(usage) = uses.last_mut() {
                            usage.applies = true;
                            usage.moved = !still;
                            affected.text |= !still;
                            usage.area = area;
                        }
                        continue;
                    }
                    return Err(refused(
                        "cannot shift a relative defined name, shared formula or rule",
                    ));
                }
                let Some(usage) = uses.last_mut() else {
                    continue;
                };
                usage.applies = applies;
                usage.area = area;
                usage.picks = area && (class == 0x40 || single);
                if !applies {
                    continue;
                }
                let (first, step) = if self.rows { (loc, 4) } else { (cols, 2) };
                let last = if area { first + step } else { first };
                let read = |at| -> Result<u32> {
                    Ok(if self.rows {
                        get(data, at)?
                    } else {
                        u32::from(read_u16_le_at(data, at)? & 0x3fff)
                    })
                };
                let (a, b) = (read(first)?, read(last)?);
                if a > b || b >= self.limit() {
                    return Err(unsupported());
                }
                usage.lines = (a, b);
                // The formula picks along the other axis.
                usage.picks &= a != b;
                if a == 0 && b == self.limit() - 1 {
                    usage.place = Place::Resized;
                    usage.moved = true;
                    continue;
                }
                let Some((new_a, new_b)) = self.interval(a, b)? else {
                    // PtgRefErr and PtgAreaErr have the same width and
                    // operand class as the original reference.
                    let opcode = match (xti.is_some(), area) {
                        (true, true) => ptg_types::PTG_AREA_ERR_3D,
                        (true, false) => ptg_types::PTG_REF_ERR_3D,
                        (false, true) => ptg_types::PTG_AREA_ERR,
                        (false, false) => ptg_types::PTG_REF_ERR,
                    };
                    data[start] = data[start] & 0x60 | opcode & 0x1f;
                    data[loc..tokens.start + span.end].fill(0);
                    usage.place = Place::Gone;
                    usage.moved = true;
                    affected.text = true;
                    continue;
                };
                if new_a >= self.limit() {
                    return Err(unsupported());
                }
                // The sheet has no cells for the end of a shifted area.
                let end = new_b.min(self.limit() - 1);
                if end - new_a != b - a
                    || matches!(self.action, Action::Move(to) if a != b
                        && a <= self.at.min(to) && b >= self.at.max(to))
                {
                    usage.place = Place::Resized;
                }
                usage.moved = usage.place == Place::Resized || new_a != a;
                affected.text |= new_a != a || end != b;
                for (offset, n) in [(first, new_a), (last, end)] {
                    if self.rows {
                        put(data, offset, n)?
                    } else {
                        let col = read_u16_le_at(data, offset)? & 0xc000 | n as u16;
                        data[offset..offset + 2].copy_from_slice(&col.to_le_bytes());
                    }
                }
            }
            if k == kind::NAME {
                self.define(&parsed, &uses, &mut affected);
            } else {
                let is_error = k == kind::FMLA_ERROR;
                affected.changed |= self.affects(&parsed, &uses, Some(local), still, is_error);
            }
        }
        Ok(affected)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::formula::Context;

    #[test]
    fn calculated_columns_and_totals_store_coordinates_even_for_relative_references() {
        let context = Context::default();
        for rows in [true, false] {
            let shift = Shift {
                action: Action::Insert,
                at: 0,
                count: 1,
                blank: false,
                rows,
                sheet: 0,
                limits: crate::raw::Limits::DEFAULT,
                context: &context,
            };
            // A11 and C11:C13, with both axes relative as saved by Excel.
            let mut column = [0, 7, 0, 0, 0, 0x44, 10, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0];
            let mut total = [
                0, 13, 0, 0, 0, 0x25, 10, 0, 0, 0, 12, 0, 0, 0, 2, 0xc0, 2, 0xc0, 0, 0, 0, 0,
            ];
            let mut expected_column = column;
            let mut expected_total = total;
            expected_column[if rows { 6 } else { 10 }] += 1;
            for at in if rows { [6, 10] } else { [14, 16] } {
                expected_total[at] += 1;
            }
            let effects = Effects::default();
            shift
                .formulas(kind::LIST_CC_FMLA, &mut column, true, false, &effects)
                .unwrap();
            shift
                .formulas(kind::LIST_TR_FMLA, &mut total, true, false, &effects)
                .unwrap();
            assert_eq!(column, expected_column);
            assert_eq!(total, expected_total);
        }
    }
}
