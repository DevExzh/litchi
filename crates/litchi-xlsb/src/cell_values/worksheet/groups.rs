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
    Remove,
    Formula(&'a str, &'a CellFormula),
}

fn unsupported(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        "edit_formula_group",
        reason,
    )
}

pub(crate) fn partial_result_group(range: crate::formula::Range, table: bool) -> Error {
    let kind = if table { "what-if table" } else { "array" };
    Error::GridDependency {
        reason: format!("edit the entire {kind} {}", range.to_a1()).into_boxed_str(),
        placement: false,
    }
}

fn inconsistent() -> Error {
    unsupported(
        "the formula group has missing or inconsistent members, so repair it in Excel first",
    )
}

impl Draft {
    // BrtArrFmla follows its anchor. Replacing it can leave every stored
    // cell (including its PtgExp pointer and cached result) byte-identical.
    pub(super) fn changed_arrays(
        &self,
    ) -> Result<super::BTreeMap<Reference, crate::formula::Range>> {
        let mut anchors = super::BTreeMap::new();
        if let Some(metadata) = &self.metadata
            && !metadata.definitions.is_empty()
        {
            for group in &metadata.formula_groups {
                if let Some(payload) = metadata.definitions.get(&group.offset)
                    && !payload.is_empty()
                    && payload != group.payload(&self.source, self.limits.raw)?
                {
                    anchors.insert(group.anchor, group.range);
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

    pub(super) fn metadata_at(&mut self, at: Reference) -> Result<&super::SourceMetadata> {
        let metadata = self.source_metadata()?;
        if metadata.reserved_rows.contains(&at.row()) {
            return Err(unsupported(
                "this row contains a reserved cell record, so resave it in Excel first",
            ));
        }
        Ok(metadata)
    }

    pub(in crate::cell_values) fn group_at(
        &mut self,
        at: Reference,
    ) -> Result<Option<FormulaGroupRange>> {
        let metadata = self.metadata_at(at)?;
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

    // Select by the actual coordinates, not their bounding box. Selections
    // may be sparse. A batch never pools coordinates across commands.
    pub(in crate::cell_values) fn clear_result_groups(
        &mut self,
        cells: &mut dyn Iterator<Item = Result<Reference>>,
    ) -> Result<()> {
        let metadata = self.source_metadata()?;
        if !metadata
            .formula_groups
            .iter()
            .any(|g| g.kind != Kind::Shared)
        {
            return Ok(());
        }
        let mut selected = super::BTreeSet::new();
        let mut offsets = super::BTreeSet::new();
        for cell in cells {
            let at = cell?;
            if let Some(group) = self.group_at(at)?
                && group.kind != Kind::Shared
            {
                offsets.insert(group.offset);
                selected.insert(at);
            }
        }
        if offsets.is_empty() {
            return Ok(());
        }
        let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
        for &group in &metadata.formula_groups {
            if !offsets.contains(&group.offset) {
                continue;
            }
            let members = self.members(group)?;
            if members
                .iter()
                .any(|&i| !selected.contains(&self.entries[i].cell.reference))
            {
                return Err(group.partial());
            }
        }
        let metadata = self.source_metadata()?;
        for offset in offsets {
            metadata.definitions.insert(offset, Vec::new());
        }
        for at in selected {
            let index = self.required_index(at)?;
            self.entries[index].cell.formula = None;
            self.entries[index].cell.value = Value::Blank;
        }
        Ok(())
    }

    pub(in crate::cell_values) fn edit_group(
        &mut self,
        at: Reference,
        action: Assignment<'_>,
    ) -> Result<Option<bool>> {
        // Replacing a known cell keeps the row spans and the relative
        // positions of opaque records. An insertion or deletion cannot
        // reconstruct those spans without knowing every column.
        let metadata = self.source_metadata()?;
        if metadata.reserved_rows.contains(&at.row())
            && !matches!(action, Assignment::Remove)
            && metadata.source_cells.contains(&at)
            && !metadata.formula_group_metadata_invalid
            && !metadata
                .formula_groups
                .iter()
                .any(|group| group.contains(at))
        {
            return Ok(None);
        }
        let Some(group) = self.group_at(at)? else {
            return Ok(None);
        };
        if group.kind == Kind::Shared {
            // A follower may be absent or hold an independent value. Excel
            // retains the original definition when saving such a range.
            if at != group.anchor && !matches!(action, Assignment::Formula(..)) {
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
            if at == group.anchor {
                self.unshare(group, &definition)?;
            }
            return Ok(None);
        }

        if group.count() != 1 {
            return Err(group.partial());
        }
        self.members(group)?;
        self.source_metadata()?
            .definitions
            .insert(group.offset, Vec::new());
        Ok(None)
    }

    pub(in crate::cell_values) fn set_table_inputs(
        &mut self,
        outputs: &mut dyn Iterator<Item = Reference>,
        row: Option<Reference>,
        column: Option<Reference>,
    ) -> Result<bool> {
        let missing = || unsupported("select the complete output of one existing what-if table");
        let first = outputs.next().ok_or_else(missing)?;
        let group = self
            .group_at(first)?
            .filter(|g| g.kind == Kind::Table)
            .ok_or_else(missing)?;
        let members = self.members(group)?;
        if !members
            .iter()
            .map(|&i| self.entries[i].cell.reference)
            .eq(std::iter::once(first).chain(outputs))
        {
            return Err(group.partial());
        }
        let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
        let data = match metadata.definitions.get(&group.offset) {
            Some(d) => d.as_slice(),
            None => group.payload(&self.source, self.limits.raw)?,
        };
        let flags = data[32];
        // BrtTable stores the single input in the first slot for either orientation.
        let inputs = match (flags & 3, row, column) {
            (0, None, Some(input)) | (1, Some(input), None) => [Some(input), None],
            (2 | 3, Some(r), Some(c)) if r != c => [Some(r), Some(c)],
            _ => {
                return Err(unsupported(
                    "keep the row and column inputs of the existing what-if table",
                ));
            },
        };
        let range = group.range;
        let mut changed = data.to_vec();
        for (slot, input) in inputs.into_iter().flatten().enumerate() {
            if (range.row_first.saturating_sub(1)..=range.row_last).contains(&input.row())
                && (range.col_first.saturating_sub(1)..=range.col_last).contains(&input.column())
            {
                return Err(unsupported(
                    "choose an input outside the what-if table and its headings",
                ));
            }
            let pos = 16 + 8 * slot;
            changed[pos..pos + 4].copy_from_slice(&input.row().to_le_bytes());
            changed[pos + 4..pos + 8].copy_from_slice(&input.column().to_le_bytes());
            changed[32] &= !(4 << slot);
        }
        if changed == data {
            return Ok(false);
        }
        self.source_metadata()?
            .definitions
            .insert(group.offset, changed);
        // BrtTable results are stored as ordinary cells. Their old numbers
        // no longer describe the model with these inputs.
        for index in members {
            self.entries[index].cell.value = Value::Blank;
        }
        Ok(true)
    }

    pub(in crate::cell_values) fn replace_array(
        &mut self,
        at: Reference,
        text: &str,
        compiled: CellFormula,
    ) -> Result<crate::formula::Range> {
        let group = self
            .group_at(at)?
            .filter(|g| g.kind == Kind::Array)
            .ok_or_else(|| unsupported("select a member of an existing array formula"))?;
        self.members(group)?;
        let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
        let data = match metadata.definitions.get(&group.offset) {
            Some(bytes) => bytes.as_slice(),
            None => group.payload(&self.source, self.limits.raw)?,
        };
        let mut array = Group::parse_array(data, self.limits.raw)?;
        let stored = CellFormula::from_source(0, array.formula.rgce, array.formula.rgcb)?;
        if !stored.matches(&compiled, text, self.limits.raw) {
            array.formula = ParsedFormula {
                rgce: compiled.tokens,
                rgcb: compiled.ancillary,
            };
            array.always_calculate = true;
            let replacement = array.to_record_data(self.limits.raw)?;
            self.source_metadata()?
                .definitions
                .insert(group.offset, replacement);
        }
        Ok(group.range)
    }

    /// Give the grid shifter ordinary references for the surviving members
    /// when a line deletion cuts a shared range or removes its anchor.
    pub(crate) fn expand_shared(mut self, offsets: &[usize]) -> Result<Vec<u8>> {
        for i in 0..self.source_metadata()?.formula_groups.len() {
            let group = self.source_metadata()?.formula_groups[i];
            if group.kind == Kind::Shared && offsets.binary_search(&group.offset).is_ok() {
                let payload = group.payload(&self.source, self.limits.raw)?;
                let definition = Group::parse_shared(payload, self.limits.raw)?.formula;
                self.unshare(group, &definition)?;
            }
        }
        super::rebuild_stream(&self)
    }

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
        // A follower's expanded expression still reads the same inputs.
        // Keep tracing it, but don't treat the change of encoding as a write.
        let metadata = self.metadata.as_mut().ok_or_else(inconsistent)?;
        for (index, formula) in members.into_iter().zip(formulas) {
            let cell = &mut self.entries[index].cell;
            if cell.reference != group.anchor {
                metadata.expanded.insert(cell.reference);
            }
            cell.formula = Some(formula);
        }
        let metadata = self.source_metadata()?;
        metadata.expanded_bytes = bytes;
        metadata.definitions.insert(group.offset, Vec::new());
        Ok(())
    }

    fn members(&self, group: FormulaGroupRange) -> Result<Vec<usize>> {
        let metadata = self.metadata.as_ref().ok_or_else(inconsistent)?;
        let range = group.range;
        if metadata
            .reserved_rows
            .range(range.row_first..=range.row_last)
            .next()
            .is_some()
        {
            return Err(unsupported(
                "a result row contains a reserved cell record, so resave it in Excel first",
            ));
        }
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
        if group.kind != Kind::Shared && members.len() as u64 != group.count() {
            return Err(inconsistent());
        }
        Ok(members)
    }
}

impl FormulaGroupRange {
    fn count(self) -> u64 {
        u64::from(self.range.row_last - self.range.row_first + 1)
            * u64::from(self.range.col_last - self.range.col_first + 1)
    }

    fn partial(self) -> Error {
        partial_result_group(self.range, self.kind == Kind::Table)
    }

    fn owns(self, formula: Option<&CellFormula>) -> bool {
        if self.kind == Kind::Table {
            // Excel stores these results as values. A separate formula
            // inside the rectangle would have its own dependencies.
            return formula.is_none();
        }
        formula.is_some_and(|f| {
            f.tokens.first() == Some(&crate::formula::ptg_types::PTG_EXP)
                && f.tokens[1..] == self.anchor.row().to_le_bytes()
                && f.ancillary == self.anchor.column().to_le_bytes()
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
        if let Token::CellRef {
            row,
            col,
            row_relative,
            col_relative,
        } = token
            && field[0] & 0x1f == 0x0c
        {
            field[0] -= 8;
            field[1..5].copy_from_slice(&row.to_le_bytes());
            put_column(&mut field[5..], col, row_relative, col_relative);
        } else if let Token::AreaRef {
            row_first,
            row_last,
            col_first,
            col_last,
            row_first_relative,
            row_last_relative,
            col_first_relative,
            col_last_relative,
        } = token
            && field[0] & 0x1f == 0x0d
        {
            field[0] -= 8;
            field[1..5].copy_from_slice(&row_first.to_le_bytes());
            field[5..9].copy_from_slice(&row_last.to_le_bytes());
            put_column(
                &mut field[9..11],
                col_first,
                row_first_relative,
                col_first_relative,
            );
            put_column(
                &mut field[11..],
                col_last,
                row_last_relative,
                col_last_relative,
            );
        }
    }
    CellFormula::from_source(0, tokens, definition.rgcb.clone())
}

fn put_column(field: &mut [u8], column: u32, row_relative: bool, col_relative: bool) {
    let [low, high, ..] = column.to_le_bytes();
    field[0] = low;
    field[1] = high | (u8::from(row_relative) << 7) | (u8::from(col_relative) << 6);
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::{Encoder, Records, kind};

    fn at(row: u32, column: u32) -> Reference {
        Reference::new(row, column).expect("cell")
    }

    #[test]
    fn shared_area_crosses_each_fixed_end_independently() {
        // The moving corner is the current cell and the other is $C$5.
        let formula = ParsedFormula {
            rgce: vec![0x2d, 0, 0, 0, 0, 4, 0, 0, 0, 0, 0xc0, 2, 0],
            rgcb: Vec::new(),
        };
        use crate::package::cell::CheckedFormula;
        let display = CheckedFormula::check(
            &formula.rgce,
            &[],
            Some((5, 3)),
            &crate::package::formula::Context::default(),
            Limits::DEFAULT,
        )
        .unwrap();
        assert!(matches!(display, CheckedFormula::Resolved(text) if text == "D6:$C$5"));
        for (row, column, rows, columns) in [
            (2, 1, [2, 4], [1, 0xc0, 2, 0]),
            (5, 1, [4, 5], [1, 0x40, 2, 0x80]),
            (2, 3, [2, 4], [2, 0x80, 3, 0x40]),
            (5, 3, [4, 5], [2, 0, 3, 0xc0]),
        ] {
            let cell = expand(&formula, at(row, column), Limits::DEFAULT).expect("expand area");
            let mut expected = vec![0x25, rows[0], 0, 0, 0, rows[1], 0, 0, 0];
            expected.extend(columns);
            assert_eq!(cell.tokens(), expected);
        }
    }

    // B2 anchors a group that covers B2, A3, B3 and A4 inside A2:B4.
    fn stepped() -> Vec<u8> {
        let mut bytes = Vec::new();
        let mut out = Encoder::new(&mut bytes, Limits::DEFAULT);
        let mut put = |kind, data: &[u8]| out.write_record(kind, data).expect("record");
        put(kind::BEGIN_SHEET_DATA, &[]);
        for (row, columns) in [(1u32, &[1u32][..]), (2, &[0, 1]), (3, &[0])] {
            let mut header = row.to_le_bytes().to_vec();
            header.resize(17, 0);
            put(kind::ROW_HDR, &header);
            for column in columns {
                let mut cell = column.to_le_bytes().to_vec();
                cell.extend([0; 4]);
                cell.extend(f64::from(row).to_le_bytes());
                cell.extend([0, 0, 5, 0, 0, 0, crate::formula::ptg_types::PTG_EXP]);
                cell.extend(1u32.to_le_bytes());
                cell.extend(4u32.to_le_bytes());
                cell.extend(1u32.to_le_bytes());
                put(kind::FMLA_NUM, &cell);
                if row == 1 {
                    let mut group: Vec<u8> = [1u32, 3, 0, 1, 7]
                        .iter()
                        .flat_map(|n| n.to_le_bytes())
                        .collect();
                    // The cell one row below.
                    group.extend([0x4c, 1, 0, 0, 0, 0, 0xc0]);
                    group.extend([0; 4]);
                    put(kind::SHR_FMLA, &group);
                }
            }
        }
        put(kind::END_SHEET_DATA, &[]);
        bytes
    }

    fn definitions(data: &[u8]) -> (usize, Vec<usize>) {
        let mut offsets = Vec::new();
        for record in Records::new(data, Limits::DEFAULT) {
            let record = record.expect("record");
            if record.kind() == kind::SHR_FMLA {
                offsets.push(record.offset());
            }
        }
        (offsets.len(), offsets)
    }

    fn expanded(row: u32, column: u8) -> Vec<u8> {
        let mut tokens = vec![0x44];
        tokens.extend((row + 1).to_le_bytes());
        tokens.extend([column, 0xc0]);
        tokens
    }

    #[test]
    fn a_shared_group_belongs_to_the_cell_before_its_definition() {
        let source = stepped();
        let snapshot = super::super::read(&source).expect("snapshot");
        let formula =
            CellFormula::new(2, vec![0x1e, 1, 0], Vec::new(), Limits::DEFAULT).expect("formula");

        // The anchor leaves: every other member gets its own formula.
        let mut draft = snapshot.draft();
        let change = Assignment::Formula("1", &formula);
        assert_eq!(draft.edit_group(at(1, 1), change).expect("anchor"), None);
        draft.set_formula(at(1, 1), formula.clone()).expect("set");
        let done = draft.commit().expect("commit");
        assert_eq!(definitions(done.patch().after()).0, 0);
        for (row, column) in [(2, 0), (2, 1), (3, 0)] {
            let cell = done.snapshot().cell(at(row, column.into())).expect("read");
            let tokens = cell.and_then(|c| c.formula()).expect("formula").tokens();
            assert_eq!(tokens, expanded(row, column));
        }

        // Another member leaves: the definition stays.
        let mut draft = snapshot.draft();
        let change = Assignment::Formula("1", &formula);
        assert_eq!(draft.edit_group(at(2, 0), change).expect("member"), None);
        draft.set_formula(at(2, 0), formula).expect("set");
        let done = draft.commit().expect("commit");
        assert_eq!(definitions(done.patch().after()).0, 1);

        // A line deletion expands the group first.
        let out = snapshot
            .into_draft()
            .expand_shared(&definitions(&source).1)
            .expect("expand");
        assert_eq!(definitions(&out).0, 0);
        let expanded_sheet = super::super::read(&out).expect("snapshot");
        for (row, column) in [(1, 1), (2, 0), (2, 1), (3, 0)] {
            let cell = expanded_sheet.cell(at(row, column.into())).expect("read");
            let tokens = cell.and_then(|c| c.formula()).expect("formula").tokens();
            assert_eq!(tokens, expanded(row, column));
        }
    }
}
