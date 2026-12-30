//! Copy-on-write edits to BIFF8 shared-string runs.

use super::{
    Edit, FontChange, Reference, Result, Styles, globals, invalid, physical, resolve,
    shared_strings, stream, unsupported,
};
use crate::records::SharedStringFormatRun;

/// A single change to the text runs of a cell. Positions are zero-based.
#[derive(Debug, Clone)]
pub enum RunEdit<'a> {
    /// Insert before the given position, or append. Existing plain text becomes the first run.
    Insert {
        index: Option<usize>,
        text: &'a str,
        font: &'a FontChange,
    },
    /// Change only the supplied properties of a run.
    Set {
        index: usize,
        text: Option<&'a str>,
        font: &'a FontChange,
    },
    /// Delete a run, leaving empty text when the last run is removed.
    Remove(usize),
}

/// The replacement text and font changes for one BIFF8 shared-string cell.
#[derive(Debug, Clone, Copy)]
pub struct RichCell<'a> {
    /// Zero-based sheet position.
    pub sheet: usize,
    /// A cell backed by a LabelSst record.
    pub cell: Reference,
    /// Nonempty spans, each formatted relative to the cell's font.
    pub runs: &'a [(String, FontChange)],
}

impl crate::Commit {
    /// Install rich strings in the cells of this edit in one SST pass.
    /// Optional cell formatting is applied first so the runs inherit its font.
    ///
    /// # Errors
    /// Refuses missing or repeated targets, invalid fonts, changes to phonetic
    /// text, and text or font tables beyond the BIFF8 limits.
    pub fn with_text_runs(
        self,
        cells: &[RichCell<'_>],
        format: Option<&super::CellAppearance>,
    ) -> Result<super::super::Commit> {
        let (package, original) = self.into_parts();
        let mut edit = package.edit_sheet_features()?;
        let targets: Vec<_> = cells.iter().map(|c| (c.sheet, c.cell)).collect();
        if let Some(change) = format {
            edit.apply_appearance(&targets, change, true)?;
        }
        edit.change_runs(&targets, None, cells)?;
        let mut result = edit.commit()?;
        result.patch.before = original.before().into();
        result.diagnostics.changed = !result.patch.is_noop();
        result.diagnostics.operations += original.operation_count();
        Ok(result)
    }
}

impl Edit {
    /// Apply one run edit to a shared-string cell and return the affected position.
    ///
    /// # Errors
    /// Refuses invalid positions, empty runs, phonetic text changes, unresolved fonts
    /// and changes that exceed the workbook's font or string limits.
    pub fn edit_text_run(
        &mut self,
        sheet: usize,
        cell: Reference,
        edit: RunEdit<'_>,
    ) -> Result<usize> {
        self.change_runs(&[(sheet, cell)], Some(edit), &[])
    }

    fn change_runs(
        &mut self,
        targets: &[(usize, Reference)],
        edit: Option<RunEdit<'_>>,
        cells: &[RichCell<'_>],
    ) -> Result<usize> {
        const INLINE: &str =
            "inline text and inline rich strings are not supported for run editing";
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let mut catalog = globals(&self.stream)?;
        let mut styles = Styles::read(&self.stream, &catalog)?;
        let mut output = self.stream.clone();
        let mut locations = resolve(
            &output,
            &catalog,
            targets,
            styles.xfs.len(),
            Some(&mut styles.font_references),
            INLINE,
        )?;
        if locations.strings.is_empty()
            && self.operations == 0
            && matches!(edit, Some(RunEdit::Insert { .. }))
        {
            let (sheet, cell) = targets[0];
            // Let the row-block editor materialize a missing or blank cell.
            // Publish only the final stream in this transaction's patch.
            use crate::cell_values::Value;
            use crate::package::edit::Error as CellError;
            let map = |err| match err {
                CellError::Package(e) => super::Error::from(e),
                CellError::CellValues(e) => super::Error::from(e),
                _ => unsupported("could not create an empty text cell"),
            };
            let mut cells = self.base.edit().map_err(map)?;
            let empty = Value::Text(String::new());
            match cells
                .source_cell(sheet, cell)
                .map_err(map)?
                .map(|c| c.value())
            {
                None => cells.insert_cell(sheet, cell, empty),
                Some(Value::Blank) => cells.set_value(sheet, cell, empty),
                _ => return Err(unsupported("runs require text or an empty cell")),
            }
            .map_err(map)?;
            output = cells
                .commit()
                .map_err(map)?
                .package()
                .workbook_stream()?
                .to_vec();
            catalog = globals(&output)?;
            locations = resolve(&output, &catalog, targets, styles.xfs.len(), None, INLINE)?;
        }
        if locations.text_cells != targets.len() || targets.is_empty() {
            return Err(unsupported("rich text requires a shared-string cell"));
        }
        let strings = shared_strings(&output, &catalog, &mut styles.font_references)?;
        let count = strings.strings.len();
        if styles
            .font_references
            .highest_string
            .is_some_and(|n| n as usize >= count)
        {
            return Err(unsupported("a cell references a missing shared string"));
        }
        let mut updated_cells = Vec::new();
        let mut updates = Vec::new();
        let mut placed = 0;
        let mut phonetic = false;
        for (offset, xf, i) in locations.fields {
            let slot = super::u32_at(&output, offset + 2) as usize;
            let source = strings
                .strings
                .get(slot)
                .ok_or_else(|| unsupported("missing shared string"))?;
            let properties = strings.properties[slot].as_deref();
            let has_phonetic = properties.is_some_and(|p| p.phonetic.is_some());
            let base = styles
                .formatting
                .effective_extended_format(xf)
                .ok_or_else(|| unsupported("unresolved cell font"))?
                .font_index();
            let mut spans = match properties {
                Some(p) => crate::records::split_runs(&p.formatting_runs, source, base, true)
                    .map_err(|_| {
                        unsupported(
                            "cannot edit a run boundary that splits a UTF-16 surrogate pair",
                        )
                    })?,
                None if matches!(edit, None | Some(RunEdit::Insert { .. })) => {
                    if source.is_empty() {
                        Vec::new()
                    } else {
                        vec![(source.as_str(), base)]
                    }
                },
                None => return Err(invalid("plain text has no runs")),
            };
            // [MS-XLS] 2.5.129 FontIndex skips four. Check the source before
            // indexing the physical table or assigning a newly appended font.
            if base == 4
                || physical(base) >= styles.fonts.len()
                || spans
                    .iter()
                    .any(|&(_, id)| id == 4 || physical(id) >= styles.fonts.len())
            {
                return Err(unsupported("a run references a missing font"));
            }
            let mut font_id = |id, change: &FontChange| {
                change.validate()?;
                styles.font(id, change)
            };
            let outside = || invalid("run index is outside the cell");
            placed = match edit.as_ref() {
                None => {
                    let list = cells[i].runs;
                    if list.is_empty() {
                        return Err(invalid("a rich string needs at least one run"));
                    }
                    spans.clear();
                    for (text, font) in list {
                        spans.push((text.as_str(), font_id(base, font)?));
                    }
                    0
                },
                Some(&RunEdit::Insert { index, text, font }) => {
                    let i = index.unwrap_or(spans.len());
                    if i > spans.len() {
                        return Err(outside());
                    }
                    spans.insert(i, (text, font_id(base, font)?));
                    i
                },
                Some(&RunEdit::Set { index, text, font }) => {
                    let span = spans.get_mut(index).ok_or_else(outside)?;
                    let new = (text.unwrap_or(span.0), font_id(span.1, font)?);
                    if *span == new {
                        return Ok(index);
                    }
                    *span = new;
                    index
                },
                Some(&RunEdit::Remove(index)) => {
                    if index >= spans.len() {
                        return Err(outside());
                    }
                    spans.remove(index);
                    index
                },
            };
            // An insertion starts from an empty SST entry. Its sole run is
            // still explicit even when it inherits the cell's font.
            let plain = !matches!(edit, Some(RunEdit::Insert { .. }))
                && !(edit.is_none() && source.is_empty())
                && matches!(spans.as_slice(), [(_, id)] if *id == base);
            let mut runs = Vec::new();
            let mut text = String::new();
            let mut units = 0;
            for (part, font_index) in spans {
                if part.is_empty() {
                    return Err(invalid("a BIFF8 run needs nonempty text"));
                }
                if !plain {
                    runs.push(SharedStringFormatRun {
                        character_index: units as u16,
                        font_index,
                    });
                }
                units += part.encode_utf16().count();
                if units > 32767 {
                    return Err(invalid("cell text exceeds 32767 UTF-16 units"));
                }
                text.push_str(part);
            }
            if source != &text {
                updated_cells.push(targets[i]);
            }
            if has_phonetic && (source != &text || targets.len() != 1) {
                return Err(unsupported(
                    "phonetic text requires matching pronunciation mappings",
                ));
            }
            // Only a single change searches the original table. A batch indexes
            // new identities together when it publishes the SST.
            if targets.len() == 1
                && !has_phonetic
                && let Some(index) =
                    strings
                        .strings
                        .iter()
                        .zip(&strings.properties)
                        .position(|(s, p)| {
                            *s == text
                                && p.as_ref().map_or(runs.is_empty(), |p| {
                                    p.phonetic.is_none() && p.formatting_runs == runs
                                })
                        })
            {
                output[offset + 2..offset + 6].copy_from_slice(&(index as u32).to_le_bytes());
            } else {
                phonetic = has_phonetic;
                updates.push((offset + 2, text, runs));
            }
        }
        if !updates.is_empty() {
            crate::cell_values::write_run_strings(&mut output, count, updates, phonetic)?;
        }
        if !styles.new_fonts.is_empty() {
            stream::splice(
                &mut output,
                styles.font_end,
                styles.font_end,
                &styles.new_fonts,
            )?;
        }
        if !updated_cells.is_empty() {
            crate::cell_values::InputChange::Text(&updated_cells).invalidate(&mut output)?;
        }
        self.stream = output;
        self.operations = next;
        Ok(placed)
    }
}
