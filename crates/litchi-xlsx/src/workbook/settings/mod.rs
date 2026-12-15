//! Direct workbook settings and producer-supplied application statistics.
//! Each edit checks its source before testing equality. Workbook edits
//! splice only the requested attributes and never convert cell serials.

use std::ops::Range;

use litchi_core::edit::{Refusal, RefusalKind};
use litchi_ooxml_common::custom::Host;
use litchi_ooxml_common::properties::{Family, Snapshot};

use crate::calculation_properties::Mode;
use crate::metadata;
use crate::part_edit::Staged;
use crate::{DateSystem, EditOptions, Package, Result};

mod guard;

crate::part_edit::family!("workbook settings");

const OP: &str = "set_workbook_settings";

fn unsupported(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedContent, OP, reason)
}

/// Workbook attributes to assign. Omitted fields keep their current values.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Update {
    /// Select the 1904 date system without changing stored numbers.
    pub date_1904: Option<bool>,
    /// The zero-based position of the leftmost sheet in the primary view.
    pub first_sheet: Option<u32>,
    /// The formula calculation mode.
    pub calculation_mode: Option<Mode>,
}

impl Update {
    fn changes(self, package: &Package) -> Result<Self> {
        let book = package.workbook_ref();
        if let Some(index) = self.first_sheet
            && index as usize >= book.len()
        {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                OP,
                "firstSheet must name a sheet in the workbook",
            ));
        }
        let mut changes = self;
        if self.date_1904 == Some(book.date_system() == DateSystem::Excel1904) {
            changes.date_1904 = None;
        }
        if self.first_sheet.is_some()
            && self.first_sheet
                == book
                    .first_sheet()
                    .map_err(|_| unsupported("the existing firstSheet cannot be read"))?
        {
            changes.first_sheet = None;
        }
        if self.calculation_mode.is_some()
            && self.calculation_mode
                == book
                    .calculation_mode()
                    .map_err(|_| unsupported("the existing calculation mode cannot be read"))?
        {
            changes.calculation_mode = None;
        }
        Ok(changes)
    }

    fn splice(self, xml: &[u8], layout: &guard::Layout) -> Result<Vec<u8>> {
        let mut edits = Vec::new();
        let prefix = &layout.prefix;
        let mut assign = |range: &Option<Range<usize>>,
                          element: &str,
                          key: &str,
                          value: &str|
         -> Result<()> {
            let edit = match range {
                Some(range) if range.is_empty() => (range.clone(), format!(" {key}=\"{value}\"")),
                Some(range) => (range.clone(), value.to_owned()),
                None => {
                    let at = layout.insert_at(element.as_bytes())?;
                    let text = if element == "bookViews" {
                        format!(
                            "<{prefix}bookViews><{prefix}workbookView {key}=\"{value}\"/></{prefix}bookViews>"
                        )
                    } else {
                        format!("<{prefix}{element} {key}=\"{value}\"/>")
                    };
                    (at..at, text)
                },
            };
            edits.push(edit);
            Ok(())
        };
        // In schema order, including when two elements share an insertion point.
        if let Some(date) = self.date_1904 {
            assign(
                &layout.date,
                "workbookPr",
                "date1904",
                if date { "1" } else { "0" },
            )?;
        }
        if let Some(first) = self.first_sheet {
            assign(&layout.first, "bookViews", "firstSheet", &first.to_string())?;
        }
        if let Some(mode) = self.calculation_mode {
            let lexical = match mode {
                Mode::Automatic => "auto",
                Mode::Manual => "manual",
                Mode::AutomaticExceptTables => "autoNoTable",
            };
            assign(&layout.mode, "calcPr", "calcMode", lexical)?;
        }
        let mut output = Vec::with_capacity(xml.len());
        let mut cursor = 0;
        for (span, text) in edits {
            output.extend_from_slice(
                xml.get(cursor..span.start)
                    .ok_or_else(|| unsupported("workbook properties overlap"))?,
            );
            output.extend_from_slice(text.as_bytes());
            cursor = span.end;
        }
        output.extend_from_slice(&xml[cursor..]);
        Ok(output)
    }
}

impl Package {
    /// Assign workbook settings in one immutable edit.
    ///
    /// # Errors
    /// Refuses conditional, shared, or ambiguous targets, a sheet index
    /// outside the catalog, or a change to a signed package.
    pub fn set_workbook_settings(&self, update: Update, options: EditOptions) -> Result<Commit> {
        let mut staged = Staged::new_with_options(self, OP, options)?;
        let main = self.opc().main_document_part()?;
        guard::exclusive(self.opc(), main.partname(), true)?;
        let layout = guard::workbook(main.blob(), self.workbook_ref().len())?;
        let changes = update.changes(self)?;
        if changes != Update::default() {
            let xml = changes.splice(main.blob(), &layout)?;
            staged.replace_blob(main.partname(), xml)?;
        }
        let commit = Commit::new(staged.commit()?);
        if update.changes(commit.package())? != Update::default() {
            return Err(unsupported("workbook settings did not survive publication"));
        }
        Ok(commit)
    }

    /// Replay or undo a workbook settings edit against its exact source.
    ///
    /// # Errors
    /// Refuses a changed owner graph, a stale patch or a signed change.
    pub fn apply_workbook_settings(&self, patch: &Patch) -> Result<Self> {
        guard::exclusive(
            self.opc(),
            self.opc().main_document_part()?.partname(),
            true,
        )?;
        let after = patch.0.apply(self, OP)?;
        if !patch.is_noop()
            && self.opc().main_document_part()?.blob() == after.opc().main_document_part()?.blob()
        {
            return Err(unsupported("the settings patch targets another workbook"));
        }
        Ok(after)
    }
}

/// Producer-supplied application properties. Counts must fit a non-negative
/// XML Schema `int`. Omitted fields are preserved.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Extended {
    /// Producing application.
    pub application: Option<String>,
    /// Reported page count.
    pub pages: Option<i32>,
    /// Reported word count.
    pub words: Option<i32>,
    /// Reported character count.
    pub characters: Option<i32>,
    /// Editing time in minutes.
    pub total_time: Option<i32>,
}

fn app_source(error: metadata::Error) -> metadata::Error {
    match error {
        metadata::Error::Invalid(_) | metadata::Error::Package(_) => {
            metadata::Error::Refused(Refusal::new(
                RefusalKind::UnsupportedContent,
                OP,
                "the source document properties cannot be edited losslessly",
            ))
        },
        other => other,
    }
}

fn app_guard(error: Error) -> metadata::Error {
    match error {
        Error::Refused(refusal) => metadata::Error::Refused(refusal),
        _ => metadata::Error::Refused(Refusal::new(
            RefusalKind::UnsupportedContent,
            OP,
            "cannot establish the application property owner",
        )),
    }
}

impl Package {
    /// Assign producer statistics and application name through the metadata
    /// transaction. An absent application part is created when needed.
    ///
    /// # Errors
    /// Refuses ambiguous or shared properties, markup inside scalar values,
    /// negative counts, invalid text and signed changes.
    pub fn set_extended_properties(
        &self,
        update: Extended,
        options: metadata::EditOptions,
    ) -> std::result::Result<metadata::Commit, metadata::Error> {
        self.workbook_ref()
            .ensure_mutation_allowed(OP)
            .map_err(app_guard)?;
        let source = Snapshot::read(self.opc(), Host::Excel).map_err(app_source)?;
        let part = source.part_name(Family::App);
        let target = part.unwrap_or_else(|| source.new_part_name(Family::App));
        guard::exclusive(self.opc(), target, part.is_some()).map_err(app_guard)?;
        if let Some(xml) = source.part_bytes(Family::App) {
            guard::extended(xml).map_err(app_guard)?;
        }
        let before = source.app_props().map_err(app_source)?;
        let mut props = before.clone().unwrap_or_default();
        if let Some(name) = update.application {
            props.application = Some(name);
        }
        for (field, value) in [
            (&mut props.pages, update.pages),
            (&mut props.words, update.words),
            (&mut props.characters, update.characters),
            (&mut props.total_time, update.total_time),
        ] {
            if let Some(count) = value {
                if count < 0 {
                    return Err(metadata::Error::Invalid(
                        "application counts must be non-negative".into(),
                    ));
                }
                *field = Some(count);
            }
        }
        let mut edit = self.edit_metadata_with_options(options)?;
        if before.as_ref().unwrap_or(&Default::default()) != &props {
            edit.set_app_props(Some(props.clone()))?;
        }
        let commit = edit.commit()?;
        if commit.package().app_props()?.unwrap_or_default() != props {
            return Err(metadata::Error::Refused(Refusal::new(
                RefusalKind::UnsupportedContent,
                OP,
                "application properties did not survive publication",
            )));
        }
        Ok(commit)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn settings_reopen_and_invert_without_converting_numbers() {
        let original = Package::new().unwrap();
        let update = Update {
            date_1904: Some(true),
            first_sheet: Some(0),
            calculation_mode: Some(Mode::AutomaticExceptTables),
        };
        let edit = original
            .set_workbook_settings(update, EditOptions::default())
            .unwrap();
        let after = Package::from_bytes(&edit.package().to_bytes().unwrap()).unwrap();
        assert_eq!(after.workbook_ref().date_system(), DateSystem::Excel1904);
        assert_eq!(after.workbook_ref().first_sheet().unwrap(), Some(0));
        assert_eq!(
            after.workbook_ref().calculation_mode().unwrap(),
            update.calculation_mode
        );
        assert!(
            after
                .set_workbook_settings(update, EditOptions::default())
                .unwrap()
                .patch()
                .is_noop()
        );
        let restored = edit
            .package()
            .apply_workbook_settings(&edit.patch().inverse())
            .unwrap();
        assert!(restored.same_content(&original).unwrap());
    }

    #[test]
    fn splices_only_selected_attribute_values() {
        let xml = br#"<s:workbook xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:v="urn:v"><s:workbookPr date1904='0' v:note="x"/><s:bookViews><s:workbookView activeTab="0" firstSheet="0"/></s:bookViews><s:sheets><s:sheet/><s:sheet/></s:sheets><b:calcPr xmlns:b="http://schemas.openxmlformats.org/spreadsheetml/2006/main" calcId="15" calcMode="auto"><v:child/>untouched</b:calcPr><s:extLst/></s:workbook>"#;
        let layout = guard::workbook(xml, 2).unwrap();
        let expected = std::str::from_utf8(xml)
            .unwrap()
            .replace("date1904='0'", "date1904='1'")
            .replace("firstSheet=\"0\"", "firstSheet=\"1\"")
            .replace("calcMode=\"auto\"", "calcMode=\"manual\"");
        let update = Update {
            date_1904: Some(true),
            first_sheet: Some(1),
            calculation_mode: Some(Mode::Manual),
        };
        assert_eq!(update.splice(xml, &layout).unwrap(), expected.as_bytes());
    }

    #[test]
    fn application_properties_create_and_reopen() {
        let package = Package::new().unwrap();
        let update = Extended {
            application: Some("A & Ω".into()),
            pages: Some(0),
            words: Some(3),
            characters: Some(45),
            total_time: Some(i32::MAX),
        };
        let edit = package
            .set_extended_properties(update.clone(), Default::default())
            .unwrap();
        let after = Package::from_bytes(&edit.package().to_bytes().unwrap()).unwrap();
        let props = after.app_props().unwrap().unwrap();
        assert_eq!(props.application, update.application);
        assert_eq!(props.pages, update.pages);
        assert_eq!(props.words, update.words);
        assert_eq!(props.characters, update.characters);
        assert_eq!(props.total_time, update.total_time);
        assert!(
            after
                .set_extended_properties(update, Default::default())
                .unwrap()
                .patch()
                .is_noop()
        );
    }

    #[test]
    fn refuses_disputed_owners_and_non_scalar_replacement() {
        for child in [
            r#"<v:calcPr/>"#,
            "<calcPr/><calcPr/>",
            "<bookViews><workbookView/><workbookView/></bookViews>",
            "<v:AlternateContent/>",
            r#"<calcPr xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/ma&#105;n"/>"#,
            r#"<calcPr v:calcMode="manual"/>"#,
        ] {
            let xml = format!(
                r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:v="urn:v"><sheets><sheet/></sheets>{child}</workbook>"#
            );
            assert!(
                matches!(guard::workbook(xml.as_bytes(), 1), Err(Error::Refused(_))),
                "{child}"
            );
        }
        for child in [
            "<Words>2<!--keep--></Words>",
            "<v:Pages>4</v:Pages>",
            "<Application><v:child/></Application>",
            "<Characters>2</Characters><Characters>2</Characters>",
            "<TotalTime v:tag='1'>1</TotalTime>",
        ] {
            let xml = format!(
                r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:v="urn:v">{child}</Properties>"#
            );
            assert!(
                matches!(guard::extended(xml.as_bytes()), Err(Error::Refused(_))),
                "{child}"
            );
        }
    }
}
