//! Names owned by removed tabs, before the workbook is reparsed.

use super::{
    Error, NameScope, OpcPackage, Result, Splice, Workbook, apply_splices, index, kind, records,
};
use crate::formula::Token;
use std::collections::{HashMap, HashSet};

#[derive(Default)]
pub(in crate::cell_values) struct Scoped<'a> {
    context: Option<&'a crate::package::formula::Context>,
    dependencies: Vec<Vec<usize>>,
    deleted: Vec<bool>,
    redirects: Vec<(usize, usize)>,
    titles: HashMap<String, bool>,
    owned: Vec<bool>,
    live: Vec<bool>,
}

impl<'a> Scoped<'a> {
    pub(in crate::cell_values) fn new(book: &'a Workbook, removed: &[bool]) -> Self {
        let entries = book.formula_context.name_bindings.entries();
        let owned = |i: usize| matches!(entries[i].scope, NameScope::Sheet(tab) if removed[tab]);
        if !(0..entries.len()).any(owned) {
            return Self::default();
        }
        let owned: Vec<_> = (0..entries.len()).map(owned).collect();
        let live = owned.iter().map(|removed| !removed).collect();
        Self {
            context: Some(&book.formula_context),
            owned,
            live,
            ..Self::default()
        }
    }

    fn references<'b>(&self, tokens: &'b [Token]) -> impl Iterator<Item = usize> + use<'a, 'b> {
        let context = self.context;
        tokens.iter().filter_map(move |token| match token {
            Token::ExternalName {
                sheet_index,
                name_index,
            } if context.is_some_and(|c| c.workbook_name_xti(*sheet_index)) => {
                name_index.checked_sub(1).map(|i| i as usize)
            },
            _ => token.name_ordinal(),
        })
    }

    pub(in crate::cell_values) fn retain_references(&mut self, tokens: &[Token]) {
        if self.live.is_empty() {
            return;
        }
        for index in self.references(tokens) {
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
        dropped_tables: &HashSet<u32>,
    ) -> Result<()> {
        if self.live.is_empty() && dropped_tables.is_empty() {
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
            if !dropped_tables.is_empty()
                && tokens.iter().any(|token| {
                    matches!(token, Token::Unknown(_))
                        || matches!(token, Token::TableReference(r)
                            if r.list_index.is_some_and(|id| dropped_tables.contains(&id)))
                })
            {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "remove_sheet",
                    "a worksheet rule may refer to the table. Change the rule in Excel before deleting the sheet",
                ));
            }
            self.retain_references(&tokens);
        }
        Ok(())
    }

    pub(in crate::cell_values) fn declaration(&mut self, tokens: &[Token], deleted: bool) {
        self.deleted.push(deleted);
        if !self.live.is_empty() {
            self.dependencies.push(self.references(tokens).collect());
        }
    }

    pub(in crate::cell_values) fn resolve(&mut self, book: &Workbook) -> Result<()> {
        let entries = book.formula_context.name_bindings.entries();
        if entries.len() != self.deleted.len() {
            return Err(Error::InvalidFormat("defined-name catalog length changed"));
        }
        // A surviving name can reach local names through other names.
        // Visit each declaration at most once, even in a cycle.
        let mut pending: Vec<_> = (0..self.live.len()).filter(|&i| self.live[i]).collect();
        while let Some(i) = pending.pop() {
            // Excel rebinds a surviving operand to an existing workbook
            // name. The discarded definition cannot keep other locals alive.
            let entry = &entries[i];
            if self.owned[i]
                && entry.builtin.is_none()
                && !entry.kind.is_procedure()
                && let Some(global) = book
                    .formula_context
                    .name_bindings
                    .equivalent(entry, NameScope::Workbook)
            {
                self.redirects.push((i, global.ordinal));
                continue;
            }
            for &index in &self.dependencies[i] {
                if let Some(live) = self.live.get_mut(index)
                    && !*live
                {
                    *live = true;
                    pending.push(index);
                }
            }
        }
        for &(local, _) in &self.redirects {
            self.live[local] = false;
        }
        for (i, entry) in entries.iter().enumerate() {
            if self.deleted[i] || self.owned.get(i) == Some(&true) {
                let title = match entry.scope {
                    NameScope::Workbook => entry.spelling.clone(),
                    NameScope::Sheet(tab) => format!(
                        "{}!{}",
                        book.formula_context.worksheet_names[tab], entry.spelling
                    ),
                };
                self.titles.insert(
                    title.to_lowercase(),
                    self.live.get(i) == Some(&true) && !self.deleted[i],
                );
            }
        }
        Ok(())
    }

    /// Excel omits broken ranges from the extended properties, and lists
    /// promoted ranges without the sheet qualifier.
    pub(in crate::cell_values) fn title<'b>(&self, text: &'b str) -> Option<&'b str> {
        if self.titles.is_empty() {
            return Some(text);
        }
        let (key, bare) = match text.rsplit_once('!') {
            Some((sheet, name))
                if sheet.starts_with('\'') && sheet.ends_with('\'') && sheet.len() >= 2 =>
            {
                (
                    format!("{}!{name}", sheet[1..sheet.len() - 1].replace("''", "'"))
                        .to_lowercase(),
                    name,
                )
            },
            Some((_, name)) => (text.to_lowercase(), name),
            None => (text.to_lowercase(), text),
        };
        self.titles
            .get(&key)
            .map_or(Some(text), |&keep| keep.then_some(bare))
    }

    /// Return whether a formula now reads a different definition.
    pub(in crate::cell_values) fn prune(
        self,
        book: &Workbook,
        package: &mut OpcPackage,
    ) -> Result<bool> {
        if self.live.is_empty() {
            return Ok(false);
        }
        let entries = book.formula_context.name_bindings.entries();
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
            .filter(|entry| entry.scope == NameScope::Workbook)
            .map(|entry| entry.spelling.to_lowercase())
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
                let binding = &entries[i];
                if binding.builtin.is_some()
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
            // The workbook declaration may follow the local one. Use its
            // final one-based index only after filtering the old records.
            for &(local, global) in &self.redirects {
                map[local] = map[global];
            }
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
            removal.context = self.context;
            changes = removal.dependencies(package, stream, &records, None, &mut edits)?;
        }
        changes.push((part.partname().clone(), apply_splices(stream, edits)?));
        package.replace_part_payloads(changes)?;
        Ok(!self.redirects.is_empty())
    }
}
