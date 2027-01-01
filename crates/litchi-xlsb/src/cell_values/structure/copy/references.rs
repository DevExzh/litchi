//! The copied formulas retain their positions, but some workbook indexes change.

use super::{Error, Result, Workbook, refused};
use crate::formula::{Parser, Token, ptg_types};
use crate::raw::{Kind, Records, kind};
use litchi_sheet::names::NameScope;

pub(super) struct References<'a> {
    book: &'a Workbook,
    source: usize,
    target: u16,
    names: Vec<Option<u32>>,
    tables: Vec<(u32, u32, String)>,
}

impl<'a> References<'a> {
    pub(super) fn new(
        book: &'a Workbook,
        source: usize,
        target: u16,
        sheet: usize,
    ) -> Result<Self> {
        let entries = book.formula_context.name_bindings.entries();
        let only_here = names_of_sheet(book, source, sheet)?;
        let mut next = entries.len();
        let mut names = Vec::with_capacity(next);
        for (entry, here) in entries.iter().zip(only_here) {
            let becomes_local = here
                && entry.scope == NameScope::Workbook
                && entry.builtin.is_none()
                && !entry.kind.is_procedure()
                && !entries.iter().any(|local| {
                    local.scope == NameScope::Sheet(source)
                        && super::excel_name_eq(&local.spelling, &entry.spelling)
                });
            names.push(
                if becomes_local || entry.scope == NameScope::Sheet(source) {
                    next += 1;
                    Some(u32::try_from(next).map_err(|_error| refused("too many defined names"))?)
                } else {
                    None
                },
            );
        }
        let mut tables = Vec::new();
        let mut id = book
            .structured_tables()
            .iter()
            .map(|(_, t)| t.id)
            .max()
            .unwrap_or(0);
        for table in book.tables_on_sheet(sheet) {
            let base = table
                .display_name
                .as_ref()
                .or(table.name.as_ref())
                .ok_or_else(|| refused("a table has no name. Name it in Excel first"))?;
            if table.table_type == crate::package::table::Type::Xml || table.connection_id.is_some()
            {
                return Err(Error::GridDependency {
                    reason: format!("copy linked table {base:?} in Excel").into_boxed_str(),
                    placement: false,
                });
            }
            let name = loop {
                id = id
                    .checked_add(1)
                    .ok_or_else(|| refused("no table identifier is available"))?;
                let suffix = format!("_{id}");
                let mut length = suffix.len();
                let mut name: String = base
                    .chars()
                    .take_while(|ch| {
                        length += ch.len_utf16();
                        length <= 255
                    })
                    .collect();
                name.push_str(&suffix);
                if !book.structured_tables().iter().any(|(_, t)| {
                    [&t.name, &t.display_name]
                        .into_iter()
                        .flatten()
                        .any(|n| super::excel_name_eq(n, &name))
                }) && !book
                    .defined_names()
                    .iter()
                    .any(|n| super::excel_name_eq(n, &name))
                {
                    break name;
                }
            };
            tables.push((table.id, id, name));
        }
        Ok(Self {
            book,
            source,
            target,
            names,
            tables,
        })
    }

    // Append local names after the last declaration so no existing operand moves.
    pub(super) fn append_names(&self, stream: &mut Vec<u8>, position: usize) -> Result<()> {
        if !self.names.iter().any(Option::is_some) {
            return Ok(());
        }
        let mut added = Vec::new();
        let mut last = 0;
        let mut slots = self.names.iter();
        let mut records = Records::new(stream, self.book.raw_limits_value());
        while let Some(record) = records.next() {
            let r = record?;
            if r.kind() != kind::NAME {
                continue;
            }
            last = records.offset();
            let slot = slots
                .next()
                .ok_or(Error::InvalidFormat("missing name binding"))?;
            if slot.is_none() {
                continue;
            }
            let base = added.len() + last - r.len() - r.offset();
            added.extend_from_slice(&stream[r.offset()..last]);
            let data = &mut added[base..];
            data[5..9].copy_from_slice(
                &u32::try_from(position)
                    .map_err(|_error| refused("too many sheets"))?
                    .to_le_bytes(),
            );
            self.rebind(kind::NAME, data)?;
        }
        if slots.next().is_some() {
            return Err(refused(
                "workbook.bin has an incomplete name catalog. Resave it in Excel first",
            ));
        }
        stream.splice(last..last, added);
        Ok(())
    }

    pub(super) fn rebind(&self, k: Kind, data: &mut [u8]) -> Result<()> {
        let limits = self.book.raw_limits_value();
        let context = &self.book.formula_context;
        for [body, extra] in crate::sheet::settings::formulas(k, data, limits)? {
            let tokens = &data[body.clone()];
            if matches!(
                tokens.first(),
                Some(&(ptg_types::PTG_EXP | ptg_types::PTG_TBL))
            ) {
                continue;
            }
            let operands = Parser::with_base_cell_and_extra(tokens, &data[extra], 0, 0, limits)
                .parse_spanned()
                .map_err(|_error| {
                    refused("a formula cannot be copied. Resave the sheet in Excel first")
                })?;
            for (token, span) in operands {
                let bytes = &mut data[body.start + span.start..body.start + span.end];
                if matches!(token, Token::Unknown(_) | Token::PivotName(_)) {
                    return Err(refused(
                        "an unrecognized formula or pivot reference needs Excel to copy this sheet",
                    ));
                }
                if let Token::CellRef3d { sheet_index, .. } | Token::AreaRef3d { sheet_index, .. } =
                    token
                    && context.is_internal_single_sheet_xti(sheet_index)
                    && usize::try_from(
                        context.external_sheets[usize::from(sheet_index)].first_sheet,
                    ) == Ok(self.source)
                {
                    bytes[1..3].copy_from_slice(&self.target.to_le_bytes());
                }
                let ordinal = if let Token::ExternalName {
                    sheet_index,
                    name_index,
                } = token
                    && context.workbook_name_xti(sheet_index)
                {
                    Token::Name(name_index).name_ordinal()
                } else {
                    token.name_ordinal()
                };
                if let Some(Some(new)) = ordinal.and_then(|n| self.names.get(n)) {
                    let at = bytes.len() - 4;
                    bytes[at..].copy_from_slice(&new.to_le_bytes());
                }
                if let Token::TableReference(t) = token
                    && !t.invalid
                    && t.external.is_none()
                    && let Some((_, new, _)) = self
                        .tables
                        .iter()
                        .find(|(old, _, _)| Some(*old) == t.list_index)
                {
                    bytes[2..4].copy_from_slice(&self.target.to_le_bytes());
                    bytes[6..10].copy_from_slice(&new.to_le_bytes());
                }
            }
        }
        Ok(())
    }

    pub(super) fn table(&self, part: &dyn litchi_opc::Part) -> Result<Vec<u8>> {
        let source = part.blob();
        let limits = self.book.raw_limits_value();
        let mut out = Vec::new();
        let mut records = Records::new(source, limits);
        while let Some(r) = records.next() {
            let r = r?;
            if r.kind() == kind::BEGIN_LIST {
                let mut cursor = crate::raw::Cursor::new(r.payload(), "BrtBeginList", limits);
                cursor.skip(16)?;
                let query = cursor.read_u32()? == crate::package::table::Type::QueryTable as u32;
                let old = cursor.read_u32()?;
                if query
                    && part
                        .rels()
                        .iter()
                        .filter(|edge| {
                            !edge.is_external()
                                && matches!(
                                    edge.reltype(),
                                    super::children::QUERY | super::children::STRICT_QUERY
                                )
                        })
                        .count()
                        != 1
                {
                    return Err(Error::GridDependency {
                        reason: format!(
                            "repair the query link of {} in Excel before copying the sheet",
                            part.partname()
                        )
                        .into_boxed_str(),
                        placement: false,
                    });
                }
                let (_, new, name) = self
                    .tables
                    .iter()
                    .find(|(id, _, _)| *id == old)
                    .ok_or_else(|| {
                        refused("a table has no matching worksheet. Repair it in Excel")
                    })?;
                let name = Some(name.clone());
                let mut payload =
                    crate::sheet::settings::relabel(r.payload(), 64, &[&name, &name], limits)?
                        .ok_or_else(|| refused("a table name is duplicated"))?;
                payload[20..24].copy_from_slice(&new.to_le_bytes());
                crate::raw::Encoder::new(&mut out, limits).write_record(r.kind(), &payload)?;
            } else {
                out.extend_from_slice(&source[r.offset()..records.offset()]);
                let at = out.len() - r.len();
                self.rebind(r.kind(), &mut out[at..])?;
            }
        }
        Ok(out)
    }
}

/// Which names lead to the copied sheet and to no other one, directly or
/// through further names. Excel gives the copy its own local version of them.
fn names_of_sheet(book: &Workbook, source: usize, sheet: usize) -> Result<Vec<bool>> {
    const HERE: u8 = 1;
    const ELSEWHERE: u8 = 2;
    let limits = book.raw_limits_value();
    let context = &book.formula_context;
    let count = context.name_bindings.entries().len();
    let mut targets = vec![0; count];
    let mut readers = vec![Vec::new(); count];
    let mut name = 0;
    for record in Records::new(book.package.main_document_part()?.blob(), limits) {
        let record = record?;
        if record.kind() != kind::NAME {
            continue;
        }
        let Some(target) = targets.get_mut(name) else {
            break;
        };
        let data = record.payload();
        for [body, extra] in crate::sheet::settings::formulas(kind::NAME, data, limits)? {
            let Ok(tokens) =
                Parser::with_base_cell_and_extra(&data[body], &data[extra], 0, 0, limits).parse()
            else {
                *target |= ELSEWHERE;
                continue;
            };
            for token in tokens {
                let here = match token {
                    Token::CellRef3d { sheet_index, .. } | Token::AreaRef3d { sheet_index, .. } => {
                        context.is_internal_single_sheet_xti(sheet_index)
                            && usize::try_from(
                                context.external_sheets[usize::from(sheet_index)].first_sheet,
                            ) == Ok(source)
                    },
                    Token::TableReference(t) if !t.invalid => {
                        t.external.is_none()
                            && book
                                .tables_on_sheet(sheet)
                                .iter()
                                .any(|table| Some(table.id) == t.list_index)
                    },
                    Token::ExternalName {
                        sheet_index,
                        name_index,
                    } if context.workbook_name_xti(sheet_index) => {
                        if let Some(uses) = Token::Name(name_index)
                            .name_ordinal()
                            .and_then(|n| readers.get_mut(n))
                        {
                            uses.push(name);
                        }
                        continue;
                    },
                    Token::Name(_) => {
                        if let Some(uses) = token.name_ordinal().and_then(|n| readers.get_mut(n)) {
                            uses.push(name);
                        }
                        continue;
                    },
                    Token::ExternalName { .. } | Token::Unknown(_) | Token::PivotName(_) => false,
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
                    | Token::CellRef { .. }
                    | Token::AreaRef { .. }
                    | Token::ReferenceError { .. }
                    | Token::BinaryOp(_)
                    | Token::UnaryOp(_)
                    | Token::Function { .. }
                    | Token::TableReference(_) => continue,
                };
                *target |= if here { HERE } else { ELSEWHERE };
            }
        }
        name += 1;
    }
    // Each of the two bits passes an edge at most once, also in a cycle.
    let mut pending: Vec<_> = (0..count).filter(|&n| targets[n] != 0).collect();
    while let Some(n) = pending.pop() {
        for &reader in &readers[n] {
            let joined = targets[reader] | targets[n];
            if joined != targets[reader] {
                targets[reader] = joined;
                pending.push(reader);
            }
        }
    }
    Ok(targets.into_iter().map(|t| t == HERE).collect())
}
