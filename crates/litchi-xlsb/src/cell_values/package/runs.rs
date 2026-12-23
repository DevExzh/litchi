//! Editing individual formatting runs in shared and inline strings.

use super::{Edit, Error, Reference, Result, SharedString, SharedStringRun, StylesDraft, Value};
use crate::cell_values::{Format, format};

impl Edit {
    fn run_source(&mut self, reference: Reference) -> Result<(SharedString, u32)> {
        self.raw_mut()?.scalar_assignment_guard(reference)?;
        let cell = self
            .raw_mut()?
            .current_cell(reference)?
            .ok_or(Error::InvalidFormat("missing rich-text cell"))?;
        let style = cell.style().get();
        let source = match cell.value() {
            Value::SharedStringIndex(i) => {
                let index = *i;
                self.shared_string(index)?
            },
            Value::RichString(s) => s.clone(),
            Value::Blank
            | Value::RkNumber(_)
            | Value::Error(_)
            | Value::Boolean(_)
            | Value::Number(_)
            | Value::InlineString(_)
            | Value::FormulaStringCache(_)
            | Value::FormulaNumberCache(_)
            | Value::FormulaBooleanCache(_)
            | Value::FormulaErrorCache(_) => {
                return Err(Error::InvalidFormat("the cell has no rich-text runs"));
            },
        };
        Ok((source, style))
    }

    /// Apply font attributes to one visible rich-text run, indexed from zero.
    /// A changed shared string becomes private to this cell.
    ///
    /// # Errors
    ///
    /// Returns an error for an absent run, invalid font change or malformed style reference.
    pub fn set_run_format(
        &mut self,
        reference: Reference,
        index: usize,
        format: &Format,
    ) -> Result<bool> {
        format.validate_run()?;
        let (mut source, style) = self.run_source(reference)?;
        let runs = source.text_runs()?;
        let (_, font) = *runs.get(index).ok_or(Error::InvalidFormat(
            "rich-text run index is outside the cell",
        ))?;
        if format.is_empty() {
            return Ok(false);
        }
        // The reader omits zero-length runs and exposes an unformatted
        // prefix. Locate the last marker at the selected UTF-16 offset.
        let offset: usize = runs[..index]
            .iter()
            .map(|(text, _)| text.encode_utf16().count())
            .sum();
        let marker = source
            .runs
            .iter()
            .rposition(|r| usize::from(r.character_index) == offset);
        if self.styles.is_none() {
            self.styles = Some(StylesDraft::load(&self.base)?);
        }
        let styles = self
            .styles
            .as_mut()
            .ok_or(Error::InvalidFormat("missing styles draft"))?;
        let limits = self.base.raw_limits_value();
        let old = match font {
            Some(id) => usize::from(id),
            None => format::cell_font(&styles.bytes, style, limits)?,
        };
        let mut bytes = styles.bytes.clone();
        let font_id = format::restyle_font(&mut bytes, old, format, limits)?;
        if usize::from(font_id) == old {
            return Ok(false);
        }
        match marker {
            Some(i) => source.runs[i].font_id = font_id,
            None => source.runs.insert(
                0,
                SharedStringRun {
                    character_index: 0,
                    font_id,
                },
            ),
        }
        self.raw_mut()?
            .replace_scalar_value(reference, Value::RichString(source))?;
        if let Some(styles) = &mut self.styles
            && styles.bytes != bytes
        {
            styles.bytes = bytes;
            styles.changed = true;
        }
        Ok(true)
    }

    /// Replace the text of one formatting run. A shared string becomes private
    /// to this cell. Other cells and the fonts of surviving runs are preserved.
    pub fn set_run_text(&mut self, reference: Reference, index: usize, text: &str) -> Result<bool> {
        let (source, _) = self.run_source(reference)?;
        let runs = source.text_runs()?;
        let (before, _) = runs.get(index).ok_or(Error::InvalidFormat(
            "rich-text run index is outside the cell",
        ))?;
        if *before == text {
            return Ok(false);
        }
        if source.phonetic.is_some() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "set_run_text",
                "changing the run would invalidate phonetic character offsets",
            ));
        }
        let mut result = SharedString {
            text: String::new(),
            runs: Vec::new(),
            phonetic: None,
        };
        let reserved = source.text.len() - before.len() + text.len();
        if reserved > 4 * 32767 {
            return Err(Error::InvalidFormat(
                "cell text exceeds the XLSB string limit",
            ));
        }
        result
            .text
            .try_reserve(reserved)
            .map_err(|source| Error::Allocation {
                resource: "rich-text cell",
                source,
            })?;
        let mut offset = 0usize;
        for (i, (old, font)) in runs.into_iter().enumerate() {
            let updated = if i == index { text } else { old };
            if updated.is_empty() {
                continue;
            }
            if let Some(font_id) = font {
                result.runs.push(SharedStringRun {
                    font_id,
                    character_index: u16::try_from(offset).map_err(|_error| {
                        Error::InvalidFormat("rich-text offset exceeds the XLSB limit")
                    })?,
                });
            }
            result.text.push_str(updated);
            offset += updated.encode_utf16().count();
        }
        self.raw_mut()?
            .replace_scalar_value(reference, Value::RichString(result))?;
        Ok(true)
    }
}
