//! The definition of a shared formula belongs to its anchor. An array or
//! what-if table instead owns every result in its rectangle.

use super::{
    CellFormula, Draft, Error, FormulaGroupKind as Kind, FormulaGroupRange, Reference, Result,
    Value,
};
use crate::formula::{Group, ParsedFormula, Parser, Token};
use crate::raw::{Header, Limits};

pub(crate) enum Assignment<'a> {
    Value,
    Formula(&'a str, &'a CellFormula),
    Clear,
    Remove,
}

fn unsupported(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        "edit_formula_group",
        reason,
    )
}

fn inconsistent() -> Error {
    unsupported(
        "the formula group has missing or inconsistent members, so repair it in Excel first",
    )
}

impl Draft {
    // BrtArrFmla follows its anchor. Replacing it can leave every stored
    // cell (including its PtgExp pointer and cached result) byte-identical.
    pub(super) fn changed_array_anchors(&self) -> Result<super::BTreeSet<Reference>> {
        let mut anchors = super::BTreeSet::new();
        if let Some(metadata) = &self.metadata
            && !metadata.definitions.is_empty()
        {
            for group in &metadata.formula_groups {
                if let Some(payload) = metadata.definitions.get(&group.offset)
                    && !payload.is_empty()
                    && payload != group.payload(&self.source, self.limits.raw)?
                {
                    anchors.insert(Reference::new(
                        group.range.row_first,
                        group.range.col_first,
                    )?);
                }
            }
        }
        Ok(anchors)
    }

    pub(crate) fn groups_changed(&self) -> bool {
        self.metadata
            .as_ref()
            .is_some_and(|m| !m.definitions.is_empty())
    }

    pub(in crate::cell_values) fn group_at(
        &mut self,
        at: Reference,
    ) -> Result<Option<FormulaGroupRange>> {
        let metadata = self.source_metadata()?;
        if metadata.formula_group_metadata_invalid {
            return Err(inconsistent());
        }
        if metadata.formula_groups.is_empty() {
            return Ok(None);
        }
        let cell = self.current_cell(at)?;
        let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
        let mut selected = None;
        for &group in &metadata.formula_groups {
            if !group.contains(at)
                || metadata
                    .definitions
                    .get(&group.offset)
                    .is_some_and(Vec::is_empty)
            {
                continue;
            }
            // Excel can leave holes in a shared range, even other groups.
            if group.kind == Kind::Shared && !group.owns(cell.and_then(super::StoredCell::formula))
            {
                continue;
            }
            if selected.replace(group).is_some() {
                return Err(inconsistent());
            }
        }
        Ok(selected)
    }

    /// Some means the entire assignment was handled here. None leaves an
    /// ordinary cell to the caller, possibly after unsharing its formula.
    pub(crate) fn edit_group(
        &mut self,
        at: Reference,
        action: Assignment<'_>,
    ) -> Result<Option<bool>> {
        let group = self.group_at(at)?;
        self.apply_group(at, group, action)
    }

    pub(in crate::cell_values) fn apply_group(
        &mut self,
        at: Reference,
        selected: Option<FormulaGroupRange>,
        action: Assignment<'_>,
    ) -> Result<Option<bool>> {
        let Some(group) = selected else {
            return Ok(None);
        };
        let range = group.range;
        let first = Reference::new(range.row_first, range.col_first)?;
        if group.kind == Kind::Shared {
            // A follower may be absent or hold an independent value. Excel
            // retains the original definition when saving such a range.
            if at != first && !matches!(action, Assignment::Formula(..)) {
                return Ok(None);
            }
            let data = group.payload(&self.source, self.limits.raw)?;
            let definition = Group::parse_shared(data, self.limits.raw)?.formula;
            if let Assignment::Formula(text, compiled) = action {
                let stored = expand(&definition, at, self.limits.raw)?;
                if stored.matches(compiled, text, self.limits.raw) {
                    return Ok(Some(false));
                }
            }
            if at == first {
                self.unshare(group, &definition)?;
            }
            return Ok(None);
        }

        let members = self.members(group)?;
        let count = u64::from(range.row_last - range.row_first + 1)
            * u64::from(range.col_last - range.col_first + 1);
        if members.len() as u64 != count {
            return Err(inconsistent());
        }
        let replacement = match action {
            Assignment::Formula(text, compiled) if group.kind == Kind::Array => {
                let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
                let data = match metadata.definitions.get(&group.offset) {
                    Some(bytes) => bytes.as_slice(),
                    None => group.payload(&self.source, self.limits.raw)?,
                };
                let mut array = Group::parse_array(data, self.limits.raw)?;
                let stored = CellFormula::from_source(0, array.formula.rgce, array.formula.rgcb)?;
                if stored.matches(compiled, text, self.limits.raw) {
                    return Ok(Some(false));
                }
                array.formula = ParsedFormula {
                    rgce: compiled.tokens.clone(),
                    rgcb: compiled.ancillary.clone(),
                };
                array.always_calculate = true;
                array.to_record_data(self.limits.raw)?
            },
            Assignment::Clear | Assignment::Remove => {
                for index in members {
                    let cell = &mut self.entries[index].cell;
                    if matches!(action, Assignment::Remove) {
                        self.removed.insert(cell.reference);
                    } else {
                        cell.formula = None;
                        cell.value = Value::Blank;
                    }
                }
                Vec::new()
            },
            Assignment::Value | Assignment::Formula(..) => {
                return Err(unsupported(
                    "clear the entire array or data table with clear=true before writing an individual result",
                ));
            },
        };
        self.source_metadata()?
            .definitions
            .insert(group.offset, replacement);
        Ok(Some(true))
    }
}

impl Draft {
    fn unshare(&mut self, group: FormulaGroupRange, definition: &ParsedFormula) -> Result<()> {
        let members = self.members(group)?;
        // Bound the expansion before making any copies. Keep the cached
        // result, flags and formatting of every surviving member.
        let size = definition.rgce.len().saturating_add(definition.rgcb.len());
        let bytes = self
            .source_metadata()?
            .expanded_bytes
            .saturating_add(members.len().saturating_mul(size));
        if bytes > self.limits.source_bytes {
            return Err(Error::InvalidLength {
                expected: self.limits.source_bytes,
                found: bytes,
            });
        }
        let mut formulas = Vec::with_capacity(members.len());
        for &index in &members {
            let cell = &self.entries[index].cell;
            let mut formula = expand(definition, cell.reference, self.limits.raw)?;
            formula.flags = cell.formula().ok_or_else(inconsistent)?.flags();
            formulas.push(formula);
        }
        for (index, formula) in members.into_iter().zip(formulas) {
            self.entries[index].cell.formula = Some(formula);
        }
        let metadata = self.source_metadata()?;
        metadata.expanded_bytes = bytes;
        metadata.definitions.insert(group.offset, Vec::new());
        Ok(())
    }

    fn members(&self, group: FormulaGroupRange) -> Result<Vec<usize>> {
        let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
        let range = group.range;
        let first = Reference::new(range.row_first, range.col_first)?;
        let last = Reference::new(range.row_last, range.col_last)?;
        let mut members = Vec::new();
        for &reference in metadata.source_cells.range(first..=last) {
            if group.contains(reference) {
                let index = self.required_index(reference)?;
                if group.owns(self.entries[index].cell.formula()) {
                    members.push(index);
                } else if group.kind != Kind::Shared {
                    return Err(inconsistent());
                }
            }
        }
        Ok(members)
    }
}

impl FormulaGroupRange {
    pub(in crate::cell_values) fn is_array(self) -> bool {
        self.kind == Kind::Array
    }

    fn owns(self, formula: Option<&CellFormula>) -> bool {
        if self.kind == Kind::Table {
            // Excel stores these results as values. A separate formula
            // inside the rectangle would have its own dependencies.
            return formula.is_none();
        }
        formula.is_some_and(|f| {
            f.tokens.first() == Some(&crate::formula::ptg_types::PTG_EXP)
                && f.tokens[1..] == self.range.row_first.to_le_bytes()
                && f.ancillary == self.range.col_first.to_le_bytes()
        })
    }

    fn payload(self, source: &[u8], limits: Limits) -> Result<&[u8]> {
        let record = &source[self.offset..];
        let (header, start) = Header::parse(record, limits)?;
        Ok(&record[start..start + header.len()])
    }
}

// Keep operand classes, control flow and auxiliary bytes intact. Only the
// offset tokens become ordinary references, with exactly the same width.
fn expand(definition: &ParsedFormula, at: Reference, limits: Limits) -> Result<CellFormula> {
    let mut tokens = definition.rgce.clone();
    let mut parser = Parser::with_base_cell_and_extra(
        &definition.rgce,
        &definition.rgcb,
        at.row(),
        at.column(),
        limits,
    );
    let opaque = || {
        unsupported("the shared formula contains an unreadable token, so unshare it in Excel first")
    };
    for (token, span) in parser.parse_spanned().map_err(|_error| opaque())? {
        let field = &mut tokens[span];
        if matches!(token, Token::Unknown(_)) {
            return Err(opaque());
        }
        if let Token::CellRef { row, col, .. } = token
            && field[0] & 0x1f == 0x0c
        {
            field[0] -= 8;
            field[1..5].copy_from_slice(&row.to_le_bytes());
            put_column(&mut field[5..], col);
        } else if let Token::AreaRef {
            row_first,
            row_last,
            col_first,
            col_last,
            ..
        } = token
            && field[0] & 0x1f == 0x0d
        {
            field[0] -= 8;
            field[1..5].copy_from_slice(&row_first.to_le_bytes());
            field[5..9].copy_from_slice(&row_last.to_le_bytes());
            put_column(&mut field[9..11], col_first);
            put_column(&mut field[11..], col_last);
        }
    }
    CellFormula::from_source(0, tokens, definition.rgcb.clone())
}

fn put_column(field: &mut [u8], column: u32) {
    let [low, high, ..] = column.to_le_bytes();
    field[0] = low;
    field[1] = (field[1] & 0xc0) | high;
}
