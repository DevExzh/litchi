//! Editing individual formatting runs in shared and inline strings.

use super::{
    Edit, Error, Reference, Result, Scalar, SharedString, SharedStringRun, StylesDraft, Value,
};
use crate::cell_values::{Format, format, worksheet::MAX_CELL_STRING_UNITS};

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

    /// The direct value of a cell without its formatting runs. A missing
    /// cell is [`Scalar::Blank`]; a formula has no direct value.
    pub fn scalar(&mut self, reference: Reference) -> Result<Option<Scalar>> {
        let Some(cell) = self.raw_mut()?.current_cell(reference)? else {
            return Ok(Some(Scalar::Blank));
        };
        if cell.formula().is_some() {
            return Ok(None);
        }
        Ok(Some(match cell.value() {
            Value::Number(value) | Value::RkNumber(value) => Scalar::Number(*value),
            Value::Boolean(value) => Scalar::Boolean(*value),
            Value::Error(value) => Scalar::Error(*value),
            Value::InlineString(text) => Scalar::Text(text.clone()),
            Value::RichString(string) => Scalar::Text(string.text.clone()),
            Value::SharedStringIndex(index) => {
                let index = *index;
                Scalar::Text(self.shared_string(index)?.text)
            },
            Value::Blank => Scalar::Blank,
            Value::FormulaStringCache(_)
            | Value::FormulaNumberCache(_)
            | Value::FormulaBooleanCache(_)
            | Value::FormulaErrorCache(_) => return Ok(None),
        }))
    }

    /// Store `runs` as the text of a cell. A run without a format shows the
    /// font of the cell.
    pub(super) fn set_runs(
        &mut self,
        reference: Reference,
        runs: &[(String, Format)],
    ) -> Result<bool> {
        let current = self.raw_mut()?.current_cell(reference)?.cloned();
        let style = current.as_ref().map_or(0, |cell| cell.style().get());
        let styles = match &mut self.styles {
            Some(styles) => styles,
            slot => slot.insert(StylesDraft::load(&self.base)?),
        };
        let limits = self.base.raw_limits_value();
        let mut bytes = styles.bytes.clone();
        let base = format::cell_font(&bytes, style, limits)?;
        let mut string = SharedString {
            text: String::new(),
            runs: Vec::new(),
            phonetic: None,
        };
        let mut offset = 0;
        for (index, (text, change)) in runs.iter().enumerate() {
            change.validate_run()?;
            let font_id = format::restyle_font(&mut bytes, base, change, limits)?;
            // Text before the first marker shows the font of the cell. Text
            // without any marker is not rich text.
            if index > 0 || runs.len() == 1 || usize::from(font_id) != base {
                string.runs.push(SharedStringRun {
                    character_index: u16::try_from(offset).map_err(|_error| {
                        Error::InvalidFormat("the text has too many characters")
                    })?,
                    font_id,
                });
            }
            string.text.push_str(text);
            offset += text.encode_utf16().count();
        }
        if runs.is_empty()
            || offset > MAX_CELL_STRING_UNITS
            || runs.iter().any(|(text, _)| text.is_empty())
        {
            return Err(Error::InvalidFormat(
                "rich text needs runs with text of together at most 32767 characters",
            ));
        }
        let held = match current.as_ref().map(|cell| cell.value()) {
            Some(Value::RichString(held)) => *held == string,
            Some(Value::SharedStringIndex(index)) => self.shared_string(*index)? == string,
            _ => false,
        };
        if held {
            return Ok(false);
        }
        // A number admits the cell and gives it a record that can be replaced.
        self.set_scalar(reference, Scalar::Number(0.0))?;
        self.raw_mut()?
            .replace_scalar_value(reference, Value::RichString(string))?;
        if let Some(styles) = &mut self.styles
            && styles.bytes != bytes
        {
            styles.bytes = bytes;
            styles.changed = true;
        }
        Ok(true)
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

#[cfg(test)]
mod tests {
    use super::{Format, Reference, Scalar, Value};
    use crate::Package;
    use crate::cell_values::CellError;

    /// Rich text keeps its text, moves with its cell and leaves an equal
    /// value alone; [`super::Edit::scalar`] reads back what was stored.
    #[test]
    fn rich_text_and_errors_are_stored_and_read() {
        let source = Package::new().unwrap();
        let at = Reference::new(3, 2).unwrap();
        let bold = Format {
            bold: Some(true),
            ..Format::default()
        };
        let rich = Scalar::Rich(vec![
            ("a😀".to_owned(), Format::default()),
            ("b".to_owned(), bold),
        ]);
        let mut edit = source
            .edit_cell_values(0)
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        assert_eq!(edit.scalar(at).unwrap(), Some(Scalar::Blank));
        assert!(edit.set_scalar(at, rich.clone()).unwrap());
        assert!(!edit.set_scalar(at, rich.clone()).unwrap());
        assert_eq!(edit.scalar(at).unwrap(), Some(Scalar::Text("a😀b".into())));
        let package = edit.commit().unwrap().into_package();
        let mut edit = package
            .edit_cell_values(0)
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        assert!(!edit.set_scalar(at, rich).unwrap());
        let cell = edit.raw_mut().unwrap().current_cell(at).unwrap().unwrap();
        let Value::RichString(string) = cell.value() else {
            panic!("the cell holds no rich text");
        };
        // The marker counts UTF-16 units, and the first run has none.
        assert_eq!(string.runs.len(), 1);
        assert_eq!(string.runs[0].character_index, 3);
        let fault = Scalar::Error(CellError::from_code(0x2A).unwrap());
        assert!(edit.set_scalar(at, fault.clone()).unwrap());
        assert_eq!(edit.scalar(at).unwrap(), Some(fault));
        for empty in [vec![], vec![(String::new(), Format::default())]] {
            assert!(edit.set_scalar(at, Scalar::Rich(empty)).is_err());
        }
    }
}
