//! DOCX document properties on the root and `/metadata`.
//!
//! A set on `/` (OfficeCLI's `set / title=...`) or on `/metadata` with
//! root-metadata keys commits one leaf [`litchi_docx::metadata`]
//! transaction: the core properties, the application keys
//! (`company`, `manager`, `template`, `application` and their `extended.*`
//! spellings) and `custom.<name>`. `contentType`, which no
//! OOXML part stores, is refused with `unsupported_property`. As for XLSX
//! and PPTX, a set never stamps `modified`.

use litchi_core::FileFormat;

use super::setters::Setter;
use super::spec::DOCUMENT_REGISTRY;
use super::write::{Commit, WorkEdit};
use super::{Docx, DocxOwner};
use crate::error::{Code, Error, Result};
use crate::format::metadata;
use crate::props::Props;
use crate::registry::Operation;
use crate::target::TargetArg;

pub(super) fn is_default(key: &str) -> bool {
    key.get(.."docDefaults.".len())
        .is_some_and(|prefix| prefix.eq_ignore_ascii_case("docDefaults."))
        || key.eq_ignore_ascii_case("defaultFont")
}

impl Docx {
    /// Whether a set on `target` with `props` is a metadata set: `/metadata`,
    /// or the root with at least one property.
    pub(super) fn is_metadata_set(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
        metadata::is_target(target) || (metadata::is_root(target) && !props.is_empty())
    }

    /// A single root set may update metadata as well as the styles part.
    /// Keep both edits private until the whole set succeeds.
    pub(super) fn set_defaults(&self, props: &Props<'_>, budget: usize) -> Result<Commit> {
        self.edit_policy()?;
        let mut metadata = Props::new();
        let mut defaults = super::parts::styles(self)?
            .map(|catalog| catalog.document_defaults())
            .transpose()?
            .unwrap_or_default();
        for (key, value) in props.iter() {
            if !is_default(key.as_str()) {
                metadata.push(key.reborrow(), value.reborrow());
                continue;
            }
            let name = if key.eq_ignore_ascii_case("defaultFont") {
                "docDefaults.font"
            } else {
                key.as_str()
            };
            let (_, entry) = DOCUMENT_REGISTRY.resolve(name).map_err(|error| {
                error
                    .with_property_wire(name.to_owned())
                    .with_format(FileFormat::Docx)
            })?;
            entry
                .prepare(Operation::Set, value, |setter, value| match setter {
                    // OfficeCLI's document-wide font covers all four explicit
                    // slots. Later assignments can override individual slots.
                    Setter::RunFontLatin => {
                        setter.apply_run(&mut defaults.run, value)?;
                        Setter::RunFontEastAsia.apply_run(&mut defaults.run, value)?;
                        Setter::RunFontComplexScript.apply_run(&mut defaults.run, value)
                    },
                    Setter::ParagraphAlign
                    | Setter::ParagraphSpaceBefore
                    | Setter::ParagraphSpaceAfter
                    | Setter::ParagraphLineSpacing => {
                        setter.apply_paragraph(&mut defaults.paragraph, value)
                    },
                    Setter::ParagraphDirection => {
                        // OfficeCLI uses bidi in the default paragraph properties
                        // (ECMA-376 §17.7.5.2) and removes the legacy run flag.
                        defaults.paragraph.bidi = super::setters::bool_value(value)?;
                        defaults.run.right_to_left = None;
                        Ok(())
                    },
                    _ => setter.apply_run(&mut defaults.run, value),
                })
                .map_err(|error| {
                    error
                        .with_property_wire(name.to_owned())
                        .with_format(FileFormat::Docx)
                })?;
        }
        let source = if metadata.is_empty() {
            self.clone()
        } else {
            self.commit_metadata(&metadata)?
        };
        let editor = source.edit_with_snapshot_budget(budget)?;
        let mut edit = WorkEdit::from(source.eager_editor(editor)?)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(super::element::refusal(
                "document defaults need the owning package editor",
            ));
        };
        eager.set_document_defaults(&defaults)?;
        edit.commit(&source)
    }

    /// Commit the admitted document-property assignments of `props`; the
    /// handle's own edit policy applies (a signed document, one opened
    /// without its source, an authorized signature removal).
    fn commit_metadata(&self, props: &Props<'_>) -> Result<Docx> {
        self.edit_policy()?;
        let assignments = metadata::admit(props, FileFormat::Docx)?;
        if let Some(key) = assignments.unsupported_property() {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "the format cannot store this metadata field",
            )
            .with_property_wire(key)
            .with_format(FileFormat::Docx));
        }
        let package = if self.signature() == crate::format::signature::Signature::RemovalAuthorized
        {
            self.unsigned_package()?
        } else {
            match self.owner() {
                DocxOwner::Eager(package) => package.clone(),
                DocxOwner::Source(package) => self.promoted(package)?,
            }
        };
        let mut edit = package.edit_metadata();
        edit.update(|value| assignments.apply_core(value));
        if assignments.has_app() {
            let base = edit.app_props().map_err(native)?;
            edit.set_app_props(Some(assignments.apply_app(base)));
        }
        if assignments.has_custom() {
            let custom = assignments.apply_custom(edit.custom_props(), FileFormat::Docx)?;
            edit.set_custom_props(custom);
        }
        let commit = edit.commit().map_err(native)?;
        let changed = commit.diagnostics().changed();
        self.owner().check_source()?;
        Ok(if changed {
            self.adopt_eager_package(commit.into_package())
        } else {
            // An equal value publishes nothing.
            self.clone()
        })
    }

    /// [`Self::commit_metadata`] for single-operation `File::set`, which
    /// keeps only the handle.
    pub(super) fn set_metadata_file(&self, props: &Props<'_>) -> Result<Docx> {
        self.commit_metadata(props)
    }

    /// [`Self::commit_metadata`] for a transaction, which keeps a
    /// main-document pair per step. Metadata leaves that pair unchanged.
    /// The coordinator compares the properties of the package endpoints.
    pub(super) fn set_metadata(&self, props: &Props<'_>, snapshot_budget: usize) -> Result<Commit> {
        let file = self.commit_metadata(props)?;
        let editor = WorkEdit::from(self.edit_with_snapshot_budget(snapshot_budget)?)?;
        // Keep the admitted main part for both endpoints without committing
        // an empty body edit in the middle of an atomic group. Managed XML
        // must retain its native owner. The native commit also supplies the
        // precise error when the pair exceeds the remaining snapshot budget.
        if self.0.grouped {
            let snapshot = match &editor {
                WorkEdit::Eager(edit) => edit.source()?,
                WorkEdit::Source(edit) => edit.source()?,
            };
            if snapshot.xml_bytes().len() <= snapshot_budget / 2
                && let Ok(xml) = snapshot.shared_xml()
            {
                return Ok(Commit::from_main(file, xml.clone(), xml, 0));
            }
        }
        let (patch, diagnostics) = editor.commit_patch(self)?;
        Ok(Commit::from_parts(file, patch, diagnostics))
    }
}

/// A leaf metadata error, with the application- and custom-properties
/// failures mapped as for the other OOXML formats.
fn native(error: litchi_docx::metadata::Error) -> Error {
    match error {
        litchi_docx::metadata::Error::Properties(error) => {
            metadata::native_error(error, FileFormat::Docx)
        },
        error => Error::from(error),
    }
}
