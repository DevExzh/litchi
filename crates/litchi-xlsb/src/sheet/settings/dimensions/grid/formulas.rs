//! Patch only the address fields of parser-validated formula tokens.

use super::{Result, Shift, get, kind, put, refused};
use crate::formula::{Parser, Token, ptg_types};
use crate::package::formula::SupportingLink;
use crate::raw::Kind;
use crate::sheet::settings::table::references::formulas;
use litchi_core::binary::read_u16_le_at;

fn unsupported() -> crate::package::error::Error {
    refused("cannot safely shift this worksheet formula or defined name")
}

impl Shift<'_> {
    fn applies(&self, index: u16, local: Option<bool>) -> Result<bool> {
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

    pub(super) fn formulas(&self, k: Kind, data: &mut [u8], local: bool) -> Result<()> {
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
            for (token, span) in parsed {
                let (area, xti) = match token {
                    Token::CellRef { .. } => (false, None),
                    Token::AreaRef { .. } => (true, None),
                    Token::CellRef3d { sheet_index, .. } => (false, Some(sheet_index)),
                    Token::AreaRef3d { sheet_index, .. } => (true, Some(sheet_index)),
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
                                | kind::LIST_CC_FMLA
                                | kind::LIST_TR_FMLA
                        ))
                {
                    return Err(refused(
                        "cannot shift a relative defined name, shared formula or rule",
                    ));
                }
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
                if a == 0 && b == self.limit() - 1 {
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
                    continue;
                };
                if new_a >= self.limit() {
                    return Err(unsupported());
                }
                for (offset, n) in [(first, new_a), (last, new_b.min(self.limit() - 1))] {
                    if self.rows {
                        put(data, offset, n)?
                    } else {
                        let col = read_u16_le_at(data, offset)? & 0xc000 | n as u16;
                        data[offset..offset + 2].copy_from_slice(&col.to_le_bytes());
                    }
                }
            }
        }
        Ok(())
    }
}
