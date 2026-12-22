//! Editing individual formatting runs in shared and inline strings.

use super::{Edit, Error, Reference, Result, SharedString, SharedStringRun, Value};

impl Edit {
    /// Replace the text of one formatting run. A shared string becomes private
    /// to this cell. Other cells and the fonts of surviving runs are preserved.
    pub fn set_run_text(&mut self, reference: Reference, index: usize, text: &str) -> Result<bool> {
        self.raw_mut()?.scalar_assignment_guard(reference)?;
        let cell = self
            .raw_mut()?
            .current_cell(reference)?
            .ok_or(Error::InvalidFormat("missing rich-text cell"))?;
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
