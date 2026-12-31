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
        let mut next = entries.len();
        let mut names = Vec::with_capacity(next);
        for entry in entries {
            names.push(if entry.scope == NameScope::Sheet(source) {
                next += 1;
                Some(u32::try_from(next).map_err(|_error| refused("too many defined names"))?)
            } else {
                None
            });
        }
        let mut tables = Vec::new();
        let mut id = book
            .structured_tables()
            .iter()
            .map(|(_, t)| t.id)
            .max()
            .unwrap_or(0);
        for table in book.tables_on_sheet(sheet) {
            if table.table_type != crate::package::table::Type::Range
                || table.connection_id.is_some()
            {
                return Err(refused("copy sheets with linked tables in Excel"));
            }
            let base = table
                .display_name
                .as_ref()
                .or(table.name.as_ref())
                .ok_or_else(|| refused("a table has no name. Name it in Excel first"))?;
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

    pub(super) fn table(&self, source: &[u8]) -> Result<Vec<u8>> {
        let limits = self.book.raw_limits_value();
        let mut out = Vec::new();
        let mut records = Records::new(source, limits);
        while let Some(r) = records.next() {
            let r = r?;
            if r.kind() == kind::BEGIN_LIST {
                let mut cursor = crate::raw::Cursor::new(r.payload(), "BrtBeginList", limits);
                cursor.skip(20)?;
                let old = cursor.read_u32()?;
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
