//! Names owned by removed tabs, before the workbook is reparsed.

use super::{
    Error, NameScope, OpcPackage, Result, Splice, Workbook, apply_splices, index, kind, records,
};
use crate::formula::Token;
use std::collections::HashSet;

pub(in crate::cell_values) struct Scoped {
    owned: Vec<bool>,
    live: Vec<bool>,
}

impl Scoped {
    pub(in crate::cell_values) fn new(book: &Workbook, removed: &[bool]) -> Self {
        let entries = book.formula_context.name_bindings.entries();
        let owned = |i: usize| matches!(entries[i].scope, NameScope::Sheet(tab) if removed[tab]);
        if !(0..entries.len()).any(owned) {
            return Self {
                owned: Vec::new(),
                live: Vec::new(),
            };
        }
        let owned: Vec<_> = (0..entries.len()).map(owned).collect();
        let live = owned.iter().map(|removed| !removed).collect();
        Self { owned, live }
    }

    pub(in crate::cell_values) fn retain_references(&mut self, tokens: &[Token]) {
        if self.live.is_empty() {
            return;
        }
        for index in tokens.iter().filter_map(Token::name_ordinal) {
            if let Some(live) = self.live.get_mut(index) {
                *live = true;
            }
        }
    }

    pub(in crate::cell_values) fn retain_rule(
        &mut self,
        kind: crate::raw::Kind,
        payload: &[u8],
        limits: crate::raw::Limits,
    ) -> Result<()> {
        if self.live.is_empty() {
            return Ok(());
        }
        for [body, extra] in crate::sheet::settings::formulas(kind, payload, limits)? {
            let tokens = crate::formula::Parser::with_base_cell_and_extra(
                &payload[body],
                &payload[extra],
                0,
                0,
                limits,
            )
            .parse()?;
            self.retain_references(&tokens);
        }
        Ok(())
    }

    pub(in crate::cell_values) fn prune(
        mut self,
        book: &Workbook,
        package: &mut OpcPackage,
    ) -> Result<()> {
        if self.live.is_empty() {
            return Ok(());
        }
        // A surviving name can reference a local name through other names.
        // Walk each declaration once, including in a cycle.
        let entries = book.defined_name_entries()?;
        if entries.len() != self.live.len() {
            return Err(Error::InvalidFormat("defined-name catalog length changed"));
        }
        let mut pending: Vec<_> = (0..entries.len()).filter(|&i| self.live[i]).collect();
        while let Some(i) = pending.pop() {
            for &index in &entries[i].dependencies {
                if let Some(live) = self.live.get_mut(index)
                    && !*live
                {
                    *live = true;
                    pending.push(index);
                }
            }
        }

        let part = package.main_document_part()?;
        let stream = part.blob();
        let limits = book.raw_limits_value();
        let mut records = records(stream, limits)?;
        if records.iter().filter(|rec| rec.kind == kind::NAME).count() != entries.len() {
            return Err(Error::InvalidFormat(
                "missing source name in workbook candidate",
            ));
        }
        let mut edits = Vec::new();
        let mut occupied: HashSet<_> = entries
            .iter()
            .filter(|entry| entry.scope.is_none())
            .map(|entry| entry.name.to_lowercase())
            .collect();
        let mut next = 0u32;
        let mut map = Vec::with_capacity(entries.len());
        for rec in records.iter().filter(|r| r.kind == kind::NAME) {
            let i = map.len();
            if !self.live[i] {
                edits.push(Splice {
                    span: rec.span.clone(),
                    bytes: Vec::new(),
                });
                map.push(0);
                continue;
            }
            if self.owned[i] {
                // Excel keeps a referenced local name at workbook scope.
                let table = &book.formula_context.name_bindings;
                let binding = &table.entries()[i];
                if entries[i].built_in
                    || binding.kind.is_procedure()
                    || !occupied.insert(binding.spelling.to_lowercase())
                {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedContent,
                        "edit",
                        "a referenced local name cannot become a workbook name safely, so rename or redirect it in Excel first",
                    ));
                }
                let start = rec.payload.start + 5;
                edits.push(Splice {
                    span: start..start + 4,
                    bytes: u32::MAX.to_le_bytes().to_vec(),
                });
            }
            next = next
                .checked_add(1)
                .ok_or(Error::InvalidFormat("defined-name index exceeds u32"))?;
            map.push(next);
        }
        let mut changes = Vec::new();
        if let Some(first) = map.iter().position(|&n| n == 0) {
            let mut i = 0;
            records.retain(|record| {
                if record.kind != kind::NAME {
                    return true;
                }
                i += 1;
                map[i - 1] != 0
            });
            let count = u32::try_from(map.len())
                .map_err(|_error| Error::InvalidFormat("defined-name index exceeds u32"))?;
            let mut removal = index::Removal::new(
                part.partname(),
                u32::try_from(first + 1)
                    .map_err(|_error| Error::InvalidFormat("defined-name index exceeds u32"))?,
                count,
                limits,
            );
            removal.remap = Some(&map);
            changes = removal.dependencies(package, stream, &records, None, &mut edits)?;
        }
        changes.push((part.partname().clone(), apply_splices(stream, edits)?));
        package.replace_part_payloads(changes)?;
        Ok(())
    }
}
