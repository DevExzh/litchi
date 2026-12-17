//! Explicit calculation attributes. Absence is distinct from a schema default.

use super::{Commit, Error, OP, guard, unsupported};
use crate::workbook::SourceBackedWorkbook;
use crate::{EditOptions, Package, Result, part_edit::Staged};
use litchi_core::edit::RefusalKind;
use std::ops::Range;

/// Independently specified calculation settings. Absent fields are left alone.
/// Assigning a count or delta never enables iteration.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Calculation {
    /// Enable iterative calculation.
    pub iterate: Option<bool>,
    /// Maximum iteration count, from 1 to 32767.
    pub count: Option<u32>,
    /// Finite, non-negative convergence threshold.
    pub delta: Option<f64>,
    /// Use full precision instead of rounding to the displayed precision.
    pub full_precision: Option<bool>,
}

pub(super) const KEYS: [&str; 4] = ["iterate", "iterateCount", "iterateDelta", "fullPrecision"];

#[derive(Default)]
pub(super) struct Attributes {
    pub(super) ranges: [Range<usize>; KEYS.len()],
    pub(super) values: Calculation,
}

fn boolean(text: &str) -> Option<bool> {
    match text {
        "0" | "false" => Some(false),
        "1" | "true" => Some(true),
        _ => None,
    }
}

impl Attributes {
    pub(super) fn parse(&mut self, xml: &[u8]) -> Result<()> {
        let invalid = || unsupported("unrecognized calculation attribute");
        for (i, range) in self.ranges.iter().enumerate() {
            if range.is_empty() {
                continue;
            }
            let raw = std::str::from_utf8(&xml[range.clone()]).map_err(|_| invalid())?;
            let decoded = quick_xml::escape::unescape(raw).map_err(|_| invalid())?;
            let text = decoded.trim_matches([' ', '\t', '\r', '\n']);
            match i {
                0 => self.values.iterate = Some(boolean(text).ok_or_else(invalid)?),
                1 => self.values.count = Some(text.parse().map_err(|_| invalid())?),
                2 => {
                    self.values.delta = Some(
                        text.parse::<f64>()
                            .ok()
                            .filter(|n| n.is_finite())
                            .ok_or_else(invalid)?,
                    )
                },
                _ => self.values.full_precision = Some(boolean(text).ok_or_else(invalid)?),
            }
        }
        Ok(())
    }
}

impl Calculation {
    fn validate(self) -> Result<()> {
        if self.count.is_some_and(|n| !(1..=32767).contains(&n))
            || self.delta.is_some_and(|d| !d.is_finite() || d < 0.0)
        {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                OP,
                "invalid iteration count or convergence threshold",
            ));
        }
        Ok(())
    }

    fn replacements(self, old: Self) -> [Option<String>; KEYS.len()] {
        let flag = |b: bool| u8::from(b).to_string();
        [
            self.iterate
                .filter(|_| self.iterate != old.iterate)
                .map(flag),
            self.count
                .filter(|_| self.count != old.count)
                .map(|n| n.to_string()),
            self.delta
                .filter(|_| self.delta != old.delta)
                .map(|d| d.to_string()),
            self.full_precision
                .filter(|_| self.full_precision != old.full_precision)
                .map(flag),
        ]
    }

    fn read(xml: &[u8], sheets: usize) -> Self {
        // Most workbooks specify only a mode or a calculation engine ID.
        // Attribute names are literal even when their values use entities.
        if memchr::memmem::find(xml, b"iterate").is_none()
            && memchr::memmem::find(xml, b"fullPrecision").is_none()
        {
            return Self::default();
        }
        // Optional projection. An ambiguous physical source supplies no
        // direct settings and must not invalidate an otherwise readable book.
        let mut values = guard::calculation(xml, sheets)
            .ok()
            .map(|layout| layout.calculation.values)
            .unwrap_or_default();
        values.count = values.count.filter(|n| (1..=32767).contains(n));
        values.delta = values.delta.filter(|d| *d >= 0.0);
        values
    }
}

impl SourceBackedWorkbook {
    /// Directly assignable calculation attributes, without implicit defaults.
    pub fn calculation_settings(&self) -> Result<Calculation> {
        let data = self.source_backed_package()?.main_document_part()?.data()?;
        Ok(Calculation::read(data.as_bytes(), self.len()))
    }
}

impl Package {
    /// Directly assignable calculation attributes, without implicit defaults.
    pub fn calculation_settings(&self) -> Result<Calculation> {
        Ok(Calculation::read(
            self.opc().main_document_part()?.blob(),
            self.workbook_ref().len(),
        ))
    }

    /// Assign iteration and precision attributes without changing calculation mode.
    ///
    /// # Errors
    /// Refuses conditional or shared owners, signed changes, invalid counts
    /// and negative or non-finite thresholds.
    pub fn set_calculation_settings(
        &self,
        update: Calculation,
        options: EditOptions,
    ) -> Result<Commit> {
        update.validate()?;
        let mut staged = Staged::new_with_options(self, OP, options)?;
        let main = guard::owner(self.opc())?;
        let xml = main.blob();
        let layout = guard::calculation(xml, self.workbook_ref().len())?;
        let mut edits = Vec::new();
        let mut added = String::new();
        for (i, value) in update
            .replacements(layout.calculation.values)
            .into_iter()
            .enumerate()
        {
            let Some(value) = value else { continue };
            let range = &layout.calculation.ranges[i];
            if range.is_empty() {
                added.push_str(&format!(" {}=\"{value}\"", KEYS[i]));
            } else {
                edits.push((range.clone(), value));
            }
        }
        if !added.is_empty() {
            if let Some(range) = layout
                .calculation
                .ranges
                .iter()
                .find(|range| range.is_empty() && range.start > 0)
            {
                edits.push((range.clone(), added));
            } else {
                let at = layout.insert_at(b"calcPr")?;
                edits.push((at..at, format!("<{}calcPr{added}/>", layout.prefix)));
            }
        }
        if !edits.is_empty() {
            staged.replace_blob(main.partname(), super::splice(xml, edits)?)?;
        }
        let commit = Commit::new(staged.commit()?);
        if update
            .replacements(commit.package().calculation_settings()?)
            .iter()
            .any(Option::is_some)
        {
            return Err(unsupported(
                "calculation settings did not survive publication",
            ));
        }
        Ok(commit)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn assigning_a_limit_does_not_enable_iteration_or_set_mode() {
        let original = Package::new().unwrap();
        let settings = Calculation {
            count: Some(77),
            delta: Some(0.125),
            ..Default::default()
        };
        let edit = original
            .set_calculation_settings(settings, EditOptions::default())
            .unwrap();
        let reopened = Package::from_bytes(&edit.package().to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.calculation_settings().unwrap(), settings);
        assert_eq!(reopened.workbook_ref().calculation_mode().unwrap(), None);
        let before = edit
            .package()
            .apply_workbook_settings(&edit.patch().inverse())
            .unwrap();
        assert!(before.same_content(&original).unwrap());
    }

    #[test]
    fn rejects_shadow_calculation_attributes() {
        for extra in [
            "<calcPr/>",
            "<extLst><ext><calcPr iterate='1'/></ext></extLst>",
            "<extLst><v:data v:iterateDelta='1'/></extLst>",
        ] {
            let xml = format!(
                r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:v="urn:v"><sheets><sheet/></sheets><calcPr iterate='1'/>{extra}</workbook>"#
            );
            assert!(guard::calculation(xml.as_bytes(), 1).is_err());
        }
    }
}
