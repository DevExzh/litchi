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

impl Edit {
    /// Apply one run edit to a shared-string cell and return the affected position.
    ///
    /// # Errors
    /// Refuses invalid positions, empty runs, phonetic strings, unresolved fonts
    /// and changes that exceed the workbook's font or string limits.
    pub fn edit_text_run(
        &mut self,
        sheet: usize,
        cell: Reference,
        edit: RunEdit<'_>,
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
            &[(sheet, cell)],
            styles.xfs.len(),
            Some(&mut styles.font_references),
            INLINE,
        )?;
        if locations.strings.is_empty()
            && self.operations == 0
            && matches!(edit, RunEdit::Insert { .. })
        {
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
            locations = resolve(
                &output,
                &catalog,
                &[(sheet, cell)],
                styles.xfs.len(),
                None,
                INLINE,
            )?;
        }
        let &slot = locations
            .strings
            .iter()
            .next()
            .ok_or_else(|| unsupported("rich text requires a shared-string cell"))?;
        let (offset, xf) = locations.fields[0];
        let strings = shared_strings(&output, &catalog, &mut styles.font_references)?;
        let count = strings.strings.len();
        if slot as usize >= count
            || styles
                .font_references
                .highest_string
                .is_some_and(|n| n as usize >= count)
        {
            return Err(unsupported("a cell references a missing shared string"));
        }
        let base = styles
            .formatting
            .effective_extended_format(xf)
            .ok_or_else(|| unsupported("unresolved cell font"))?
            .font_index();
        let source = &strings.strings[slot as usize];
        let properties = strings.properties[slot as usize].as_deref();
        let mut spans = match properties {
            Some(p) if p.phonetic.is_some() => {
                return Err(unsupported(
                    "phonetic text requires matching pronunciation mappings",
                ));
            },
            Some(p) => crate::records::split_runs(&p.formatting_runs, source, base, true).map_err(
                |_| unsupported("cannot edit a run boundary that splits a UTF-16 surrogate pair"),
            )?,
            None if matches!(edit, RunEdit::Insert { .. }) => {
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
        if spans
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
        let index = match edit {
            RunEdit::Insert { index, text, font } => {
                let i = index.unwrap_or(spans.len());
                if i > spans.len() {
                    return Err(outside());
                }
                spans.insert(i, (text, font_id(base, font)?));
                i
            },
            RunEdit::Set { index, text, font } => {
                let span = spans.get_mut(index).ok_or_else(outside)?;
                let new = (text.unwrap_or(span.0), font_id(span.1, font)?);
                if *span == new {
                    return Ok(index);
                }
                *span = new;
                index
            },
            RunEdit::Remove(index) => {
                if index >= spans.len() {
                    return Err(outside());
                }
                spans.remove(index);
                index
            },
        };
        let plain = matches!(edit, RunEdit::Remove(_))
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
        // [MS-XLS] 2.5.293. Match the entire identity so a style-only edit
        // never reuses a plain or differently formatted entry with the same text.
        let existing = strings
            .strings
            .iter()
            .zip(&strings.properties)
            .position(|(s, p)| {
                *s == text
                    && p.as_ref().map_or(runs.is_empty(), |p| {
                        p.phonetic.is_none() && p.formatting_runs == runs
                    })
            });
        if let Some(index) = existing {
            output[offset + 2..offset + 6].copy_from_slice(&(index as u32).to_le_bytes());
        } else {
            crate::cell_values::write_run_string(&mut output, count, offset + 2, text, runs)?;
        }
        if !styles.new_fonts.is_empty() {
            stream::splice(
                &mut output,
                styles.font_end,
                styles.font_end,
                &styles.new_fonts,
            )?;
        }
        self.stream = output;
        self.operations = next;
        Ok(index)
    }
}
