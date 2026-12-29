//! Direct workbook settings and producer-supplied application statistics.
//! Each edit checks its source before testing equality. Workbook edits
//! splice only the requested attributes and never convert cell serials.

use std::ops::Range;

use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::custom::Host;
use litchi_ooxml_common::properties::{Family, Snapshot};

use crate::calculation_properties::Mode;
use crate::metadata;
use crate::part_edit::Staged;
use crate::{DateSystem, EditOptions, Package, Result};

mod calculation;
pub mod grid;
mod guard;
mod layout;
mod properties;
pub(crate) mod sort;
pub use layout::SheetLayout;
pub(crate) use layout::qualifier;
pub use properties::{Flags, Properties, ShowObjects};
pub mod theme;
pub use calculation::Calculation;

crate::part_edit::family!("workbook settings");

pub(crate) fn pivot_cache_slot(xml: &[u8], sheets: usize) -> Result<(usize, bool)> {
    let layout = guard::workbook(xml, sheets)?;
    let start = layout.insert_at(b"pivotCaches")?;
    Ok((start, start < layout.insert_at(b"smartTagPr")?))
}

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

    pub(super) fn invalidate_dates(self, package: &Package, stage: &mut Staged) -> Result<()> {
        if self.date_1904.is_some() {
            crate::workbook::edit::arrays::invalidate_settings(
                package.workbook_ref(),
                stage,
                crate::workbook::edit::arrays::Event::DateSystem,
            )?;
        }
        Ok(())
    }

    fn edits(
        self,
        layout: &guard::Layout,
        calculation: Calculation,
    ) -> Result<Vec<(Range<usize>, String)>> {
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
        // Add missing calculation attributes together. In particular a
        // missing calcPr needs only one element even when mode is also set.
        let mut added = String::new();
        for (i, value) in calculation
            .replacements(layout.calculation.values)
            .into_iter()
            .enumerate()
        {
            let Some(value) = value else { continue };
            let range = &layout.calculation.ranges[i];
            if range.is_empty() {
                added.push_str(&format!(" {}=\"{value}\"", calculation::KEYS[i]));
            } else {
                edits.push((range.clone(), value));
            }
        }
        if let Some(mode) = self.calculation_mode {
            let lexical = match mode {
                Mode::Automatic => "auto",
                Mode::Manual => "manual",
                Mode::AutomaticExceptTables => "autoNoTable",
            };
            if let Some(range) = &layout.mode
                && !range.is_empty()
            {
                edits.push((range.clone(), lexical.to_owned()));
            } else {
                added.push_str(&format!(" calcMode=\"{lexical}\""));
            }
        }
        if !added.is_empty() {
            if let Some(range) = layout
                .mode
                .iter()
                .chain(&layout.calculation.ranges)
                .find(|range| range.is_empty() && range.start > 0)
            {
                edits.push((range.clone(), added));
            } else {
                let at = layout.insert_at(b"calcPr")?;
                edits.push((at..at, format!("<{prefix}calcPr{added}/>")));
            }
        }
        Ok(edits)
    }
}

pub(crate) fn splice(xml: &[u8], mut edits: Vec<(Range<usize>, String)>) -> Result<Vec<u8>> {
    edits.sort_by_key(|(range, _)| range.start);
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

impl Package {
    /// Recheck workbook and document-property ownership after composing
    /// settings with other package edits.
    ///
    /// # Errors
    /// Refuses shared parts and prospective metadata names with incoming links.
    pub fn validate_settings_ownership(&self) -> Result<()> {
        guard::owner(self.opc()).map(|_| ())
    }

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
            let xml = splice(main.blob(), changes.edits(&layout, Calculation::default())?)?;
            staged.replace_blob(main.partname(), xml)?;
            changes.invalidate_dates(self, &mut staged)?;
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
        if patch.is_noop() {
            return Ok(self.clone());
        }
        let opc = self.opc();
        // A date-system change can also discard dependent worksheet results.
        let part = match patch.0.single_part_name() {
            Some(part) => part,
            None => opc.main_document_part()?.partname(),
        };
        if opc.main_document_part()?.partname() != part {
            let source = Snapshot::read(opc, Host::Excel).map_err(property_error)?;
            let expected = source
                .part_name(Family::App)
                .unwrap_or_else(|| source.new_part_name(Family::App));
            if expected != part {
                return Err(unsupported("the settings patch targets another workbook"));
            }
        }
        guard::exclusive(opc, part, opc.part_metadata(part).is_some())?;
        patch.0.apply(self, OP)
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

fn property_error(error: metadata::Error) -> Error {
    match error {
        metadata::Error::Limit {
            observed, maximum, ..
        } => Error::ResourceLimit(litchi_core::ResourceLimit {
            resource: litchi_core::Resource::Memory,
            observed: observed as u64,
            limit: maximum as u64,
            scope: "XLSX application properties".into(),
        }),
        metadata::Error::SourceChanged { expected, observed } => {
            Error::SourceChanged { expected, observed }
        },
        metadata::Error::Signed => Error::Signed,
        metadata::Error::Refused(reason) => Error::Refused(reason),
        _ => unsupported("the source document properties cannot be edited losslessly"),
    }
}

// The metadata planner supplies the part name, Id and payload. Creating
// the part also changes two manifests. Append to the source tokens so an
// unrelated mapping, comment or namespace declaration is never discarded.
fn create_app(
    opc: &mut litchi_opc::OpcPackage,
    part: &litchi_opc::PackURI,
    id: &str,
    xml: &[u8],
) -> Result<()> {
    use litchi_opc::PackURI;
    use litchi_opc::constants::{content_type, relationship_type};

    // The shared planner creates a Transitional application part.
    if opc
        .rels()
        .iter()
        .any(|link| link.reltype() == relationship_type::STRICT_OFFICE_DOCUMENT)
    {
        return Err(unsupported(
            "cannot add Transitional properties to a Strict workbook",
        ));
    }
    let root = PackURI::new("/").map_err(|_| Error::Internal("invalid root URI"))?;
    install_part(
        opc,
        &root,
        part,
        id,
        content_type::OFC_EXTENDED_PROPERTIES,
        relationship_type::EXTENDED_PROPERTIES,
        xml.to_vec(),
    )
}

fn install_part(
    opc: &mut litchi_opc::OpcPackage,
    owner: &litchi_opc::PackURI,
    part: &litchi_opc::PackURI,
    id: &str,
    ty: &str,
    kind: &str,
    xml: Vec<u8>,
) -> Result<()> {
    use litchi_opc::{BlobPart, TargetMode};
    let limits = opc.read_limits();
    let path = part.relative_ref(owner.base_uri());
    // The typed addition is authoritative. An exact source splice is
    // optional: the manifest accepted at ingress need not be spliceable.
    // try_add_part already handles any override for this name.
    let types = opc.retained_content_types_xml()?.and_then(|_| {
        let source = opc.source_content_types(limits).ok()?;
        if source.has_part_override(part) {
            return None;
        }
        source
            .with_part_overrides(&[(part, ty)], limits.max_content_types_bytes())
            .ok()
    });
    opc.try_add_part(Box::new(BlobPart::new(part.clone(), ty.to_owned(), xml)))?;
    if opc.retained_relationships_xml(owner)?.is_some() {
        let rels = opc.source_relationships(owner, limits)?;
        let updated = rels.with_relationship(
            kind,
            &path,
            id,
            TargetMode::Internal,
            limits.max_relationship_xml_bytes(),
        )?;
        opc.try_replace_relationships(&rels, &updated, limits)?;
    } else {
        let links = if owner.as_str() == "/" {
            opc.rels_mut()
        } else {
            opc.get_part_mut(owner)?.rels_mut()
        };
        links.try_add_relationship(kind.to_owned(), path, id.to_owned(), TargetMode::Internal)?;
    }
    if let Some(types) = types
        && let Ok(current) = opc.source_content_types(limits)
    {
        // Replacement validates before mutation. On failure the writer
        // still publishes the typed graph under its normal limits.
        let _ = opc.try_replace_content_types(current.bytes(), &types, limits);
    }
    Ok(())
}

impl Package {
    /// Assign producer statistics and application name through the metadata
    /// planner. An absent application part is created when needed.
    ///
    /// # Errors
    /// Refuses ambiguous or shared properties, markup inside scalar values,
    /// negative counts, invalid text and signed changes.
    pub fn set_extended_properties(
        &self,
        update: Extended,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut staged = Staged::new_with_options(self, OP, options)?;
        let source = Snapshot::read(self.opc(), Host::Excel).map_err(property_error)?;
        let part = source.part_name(Family::App);
        let target = part.unwrap_or_else(|| source.new_part_name(Family::App));
        guard::exclusive(self.opc(), target, part.is_some())?;
        if let Some(xml) = source.part_bytes(Family::App) {
            guard::extended(xml)?;
        }
        let mut props = source
            .app_props()
            .map_err(property_error)?
            .unwrap_or_default();
        let before = props.clone();
        if let Some(name) = update.application {
            if name.len() > 1_048_576 {
                return Err(Error::refused(
                    RefusalKind::InvalidValue,
                    OP,
                    "the application name exceeds the extended property text limit",
                ));
            }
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
                    return Err(Error::refused(
                        RefusalKind::InvalidValue,
                        OP,
                        "application counts must be non-negative",
                    ));
                }
                *field = Some(count);
            }
        }
        if before != props {
            let mut plan = match options.max_retained_bytes_value() {
                Some(maximum) => source.plan_with_options(
                    litchi_ooxml_common::properties::EditOptions::new().max_retained_bytes(maximum),
                ),
                None => source.plan(),
            };
            plan.set_app_props(Some(props.clone()));
            let (planned, _, _) = plan.finish().map_err(|error| match error {
                metadata::Error::Invalid(_) => Error::refused(
                    RefusalKind::InvalidValue,
                    OP,
                    "invalid application property value",
                ),
                other => property_error(other),
            })?;
            let xml = planned
                .part_bytes(Family::App)
                .ok_or(Error::Internal("missing planned application properties"))?;
            if part.is_some() {
                staged.replace_blob(target, xml.to_vec())?;
            } else {
                let id = planned
                    .relationship_id_value(Family::App)
                    .ok_or(Error::Internal("missing application relationship"))?;
                staged.update_part(target, |opc| create_app(opc, target, id, xml))?;
            }
        }
        let commit = Commit::new(staged.commit()?);
        if commit
            .package()
            .app_props()
            .map_err(property_error)?
            .unwrap_or_default()
            != props
        {
            return Err(unsupported(
                "application properties did not survive publication",
            ));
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
        assert_eq!(
            splice(xml, update.edits(&layout, Calculation::default()).unwrap()).unwrap(),
            expected.as_bytes()
        );
    }

    #[test]
    fn application_properties_create_and_reopen() {
        let fresh = Package::new().unwrap();
        let opened = Package::from_bytes(&fresh.to_bytes().unwrap()).unwrap();
        for package in [fresh, opened] {
            check_application_properties(package);
        }
    }

    fn check_application_properties(package: Package) {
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
        let replay = package.apply_workbook_settings(edit.patch()).unwrap();
        assert!(replay.same_content(edit.package()).unwrap());
        let restored = replay
            .apply_workbook_settings(&edit.patch().inverse())
            .unwrap();
        assert!(restored.same_content(&package).unwrap());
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
