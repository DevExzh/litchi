//! Editing individual formatting runs in shared and inline strings.

use super::{
    Edit, Error, Reference, Result, Scalar, SharedString, SharedStringRun, StylesDraft, Value,
};
use crate::cell_values::{Format, format, worksheet::MAX_CELL_STRING_UNITS};

impl Edit {
    fn run_source(&mut self, reference: Reference) -> Result<(SharedString, u32)> {
        if self.raw_mut()?.group_at(reference)?.is_some() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "edit_cell_values",
                "a formula result has no editable text runs",
            ));
        }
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
    /// font of the cell. Runs that repeat the stored ones change nothing. A
    /// run that replaces one with the same position or text keeps formatting
    /// that a run cannot state. Phonetic text stays with an equal text; its
    /// positions fit no other one, so another text is refused.
    pub(super) fn set_runs(
        &mut self,
        reference: Reference,
        runs: &[(String, Format)],
    ) -> Result<bool> {
        let current = self.raw_mut()?.current_cell(reference)?.cloned();
        let style = current.as_ref().map_or(0, |cell| cell.style().get());
        let held = match current.as_ref().map(|cell| cell.value()) {
            Some(Value::RichString(held)) => Some(held.clone()),
            Some(Value::SharedStringIndex(index)) => Some(self.shared_string(*index)?),
            _ => None,
        };
        let mut old = match &held {
            Some(held) => held.text_runs()?,
            None => Vec::new(),
        };
        let aligned = old.len() == runs.len();
        let mut same = aligned;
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
            let position = if aligned {
                (!old.is_empty()).then_some(0)
            } else {
                old.iter().position(|(old, _)| old == text)
            };
            let replaced = position.and_then(|at| old.drain(..=at).next_back());
            let marked = replaced.is_some_and(|(_, font)| font.is_some());
            let font = replaced.and_then(|(_, font)| font).map(usize::from);
            let font_id = format::run_font(
                &mut bytes,
                base,
                font,
                change,
                (self.base.opc_package(), limits, &self.theme_fonts),
            )?;
            same = same
                && replaced.is_some_and(|(old, _)| old == text)
                && usize::from(font_id) == font.unwrap_or(base);
            // Text before the first marker shows the font of the cell. Text
            // without any marker is not rich text.
            if index > 0 || runs.len() == 1 || marked || usize::from(font_id) != base {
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
        if let Some(phonetic) = held.as_ref().and_then(|held| held.phonetic.as_ref()) {
            if held.as_ref().is_some_and(|held| held.text != string.text) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "set_runs",
                    "changing the text would invalidate phonetic character offsets",
                ));
            }
            string.phonetic = Some(phonetic.clone());
        }
        if same || held.as_ref() == Some(&string) {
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
        let font_id = format::restyle_font(
            &mut bytes,
            old,
            format,
            (self.base.opc_package(), limits, &self.theme_fonts),
        )?;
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

    /// Runs keep what they cannot state: a theme colour, a double underline
    /// and phonetic text.
    #[test]
    fn repeated_and_changed_runs_keep_hidden_formatting() {
        let source = Package::new().unwrap();
        let at = Reference::new(0, 0).unwrap();
        let mut edit = source
            .edit_cell_values(0)
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        let bold = Format {
            bold: Some(true),
            ..Format::default()
        };
        let runs = vec![("ab".to_owned(), Format::default()), ("c".to_owned(), bold)];
        edit.set_scalar(at, Scalar::Rich(runs)).unwrap();
        // Give the second run accent 2 and a double underline, and the text
        // a phonetic reading.
        let fonts = |bytes: &[u8]| {
            let limits = crate::raw::Limits::DEFAULT;
            crate::cell_values::resources::collection(
                bytes,
                crate::raw::kind::BEGIN_FONTS,
                crate::raw::kind::END_FONTS,
                crate::raw::kind::FONT,
                limits,
            )
            .unwrap()
        };
        let styles = edit.styles.as_mut().unwrap();
        let plain = fonts(&styles.bytes).last().unwrap().clone();
        let mut hidden = plain.clone();
        hidden[8] = 2;
        hidden[12..20].copy_from_slice(&[7, 5, 0, 0, 0xED, 0x7D, 0x31, 0xFF]);
        let start = styles
            .bytes
            .windows(plain.len())
            .rposition(|bytes| bytes == plain)
            .unwrap();
        styles.bytes[start..start + plain.len()].copy_from_slice(&hidden);
        let stored = |edit: &mut super::Edit| {
            let cell = edit.raw_mut().unwrap().current_cell(at).unwrap().unwrap();
            let Value::RichString(string) = cell.value() else {
                panic!("the cell holds no rich text");
            };
            string.clone()
        };
        let mut string = stored(&mut edit);
        string.phonetic = Some(crate::package::PhoneticString {
            text: "x".to_owned(),
            runs: Vec::new(),
            font_id: 0,
            phonetic_type: crate::package::PhoneticType::Hiragana,
            alignment: crate::package::PhoneticAlignment::Left,
        });
        edit.raw_mut()
            .unwrap()
            .replace_scalar_value(at, Value::RichString(string.clone()))
            .unwrap();
        let reported = Format {
            bold: Some(true),
            italic: Some(false),
            strike: Some(false),
            underline: Some(true),
            font_size: Some(11.0),
            font_name: Some("Calibri".to_owned()),
            ..Format::default()
        };
        let rich = |text: &str, format: &Format| {
            Scalar::Rich(vec![
                ("ab".to_owned(), Format::default()),
                (text.to_owned(), format.clone()),
            ])
        };
        assert!(!edit.set_scalar(at, rich("c", &reported)).unwrap());
        assert_eq!(stored(&mut edit), string);
        // Another size leaves the rest of the font as it is.
        let larger = Format {
            font_size: Some(20.0),
            ..reported.clone()
        };
        assert!(edit.set_scalar(at, rich("c", &larger)).unwrap());
        let changed = stored(&mut edit);
        assert_eq!(changed.phonetic, string.phonetic);
        let font = usize::from(changed.runs.last().unwrap().font_id);
        hidden[..2].copy_from_slice(&400_u16.to_le_bytes());
        assert_eq!(fonts(&edit.styles.as_ref().unwrap().bytes)[font], hidden);
        // The phonetic positions fit no other text.
        assert!(edit.set_scalar(at, rich("d", &reported)).is_err());
        assert_eq!(stored(&mut edit), changed);
        // A stated color and underline replace the hidden ones.
        let direct = Format {
            font_color: Some(Some(0xFF00_FF00)),
            underline: Some(false),
            ..reported
        };
        assert!(edit.set_scalar(at, rich("c", &direct)).unwrap());
        let font = usize::from(stored(&mut edit).runs.last().unwrap().font_id);
        let font = &fonts(&edit.styles.as_ref().unwrap().bytes)[font];
        assert_eq!((font[8], font[12]), (0, 5));
    }
}
