//! XLSX document metadata on the workbook root.
//!
//! A set on `/metadata`, or on `/` as OfficeCLI spells it,
//! with OfficeCLI's document-property keys commits one leaf
//! [`litchi_xlsx::metadata`] transaction. The handle's open-time metadata is
//! replaced by the committed value, so reads of `/` observe it.

use litchi_core::{FileFormat, Metadata};
use litchi_xlsx as xlsx;

use super::write::Commit;
use super::{Xlsx, XlsxOwner};
use crate::error::Result;
use crate::format::metadata::{self, Assignments};
use crate::node::properties;
use crate::options::OpenOptions;
use crate::props::Props;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

/// The workbook view also shows fields outside the cross-format metadata model.
#[derive(Clone, Default)]
pub(super) struct Extended {
    pub(super) metadata: Metadata,
    version: Option<String>,
    lines: Option<i32>,
    paragraphs: Option<i32>,
}

impl Extended {
    pub(super) fn new(
        mut metadata: Metadata,
        app: Option<litchi_ooxml_common::properties::app::Props>,
    ) -> Self {
        let Some(app) = app else {
            return Self {
                metadata,
                ..Self::default()
            };
        };
        app.project_into(&mut metadata);
        Self {
            metadata,
            version: app.app_version,
            lines: app.lines,
            paragraphs: app.paragraphs,
        }
    }

    pub(super) fn value(&self, index: usize) -> Option<crate::node::Value<'_>> {
        use crate::node::Value;
        match index {
            9 => Some(Value::Text(self.version.as_deref()?.into())),
            10 => Some(Value::Int(self.lines?.into())),
            11 => Some(Value::Int(self.paragraphs?.into())),
            _ => None,
        }
    }
}

fn native(error: xlsx::metadata::Error) -> crate::Error {
    metadata::native_error(error, FileFormat::Xlsx)
}

/// Commit `update` to `workbook`'s metadata.
pub(super) fn commit(
    workbook: &xlsx::Package,
    update: impl FnOnce(&mut Metadata),
    custom: Option<&Assignments>,
    max_retained_bytes: Option<usize>,
) -> Result<(xlsx::Package, Metadata, bool, usize)> {
    let mut edit = match max_retained_bytes {
        Some(maximum) => workbook
            .edit_metadata_with_options(
                xlsx::metadata::EditOptions::new().max_retained_bytes(maximum),
            )
            .map_err(native)?,
        None => workbook.edit_metadata().map_err(native)?,
    };
    edit.update(update).map_err(native)?;
    if let Some(assignments) = custom.filter(|assignments| assignments.has_custom()) {
        let props =
            assignments.apply_custom(edit.custom_props().map_err(native)?, FileFormat::Xlsx)?;
        edit.set_custom_props(props).map_err(native)?;
    }
    // The staged value is the committed one; no second read of the parts.
    let metadata = edit.metadata().map_err(native)?;
    let commit = edit.commit().map_err(native)?;
    let patch_bytes = commit.patch().retained_bytes();
    let changed = commit.diagnostics().changed();
    let after = commit.into_package();
    Ok((after, metadata, changed, patch_bytes))
}

fn apply_document(
    source: &xlsx::Package,
    fields: &Assignments,
    maximum: usize,
) -> Result<(xlsx::Package, Metadata, bool, usize)> {
    commit(source, |m| fields.apply(m), Some(fields), Some(maximum))
        .map_err(|error| metadata::with_unsupported_property(error, fields.unsupported_property()))
}

impl Xlsx {
    /// Workbook settings use their own guarded transaction on the root.
    /// Theme edits may also carry document properties. Admit them separately
    /// so an unsupported field never masks the theme keys beside it.
    /// `None` for other targets and for an empty root set.
    pub(super) fn try_set_metadata(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let root = metadata::is_root(target) && !props.is_empty();
        if !(metadata::is_target(target) || root) {
            return Ok(None);
        }
        // Let worksheet assignments reach the tab editor on a sheet named metadata.
        if metadata::is_target(target)
            && metadata::sheet_assignment(props, super::SHEET_CAPABILITY_PROPS)
            && let Some(path) = target.path()
            && crate::path::resolve::find(&super::Nav::new(self), path)?.is_some()
        {
            return Ok(None);
        }
        if root
            && (props.iter().any(|(key, _)| {
                super::spec::WORKBOOK_WRITE_TABLE
                    .lookup(key.as_str())
                    .is_some_and(|(_, e)| e.spec.name.starts_with("theme."))
            }) || props.iter().all(|(key, _)| {
                // Keep protection requests together so warning mode names
                // the unsupported password and retains both lock switches.
                key.eq_ignore_ascii_case("workbook.password")
                    || key.eq_ignore_ascii_case("workbookpassword")
                    || super::spec::WORKBOOK_WRITE_TABLE
                        .lookup(key.as_str())
                        .is_some()
            }))
        {
            return self.set_settings(props, limits).map(Some);
        }
        let assignments = metadata::admit(props, FileFormat::Xlsx).map_err(|error| {
            if root {
                super::write::classify_property_error(error, &super::WORKBOOK_CAPABILITY_PROPS)
            } else {
                error
            }
        })?;
        self.set_metadata(&assignments, props.len(), limits)
            .map(Some)
    }

    // The native transactions operate on private immutable snapshots.
    // Publish only the final pair of endpoints, including on signed no-ops.
    fn set_settings(&self, props: &Props<'_>, limits: &SemanticLimits) -> Result<Commit> {
        use super::spec::{WORKBOOK_WRITE_TABLE, WorkbookSetter as Key};
        use crate::error::{Code, Error};
        use crate::registry::Operation;
        use crate::value::Scalar;
        use xlsx::calculation_properties::Mode;
        use xlsx::workbook::settings::{
            Calculation, Extended, Flags, ShowObjects, Update, theme::Fields,
        };

        let mut update = Update::default();
        let mut extended = Extended::default();
        let mut calculation = Calculation::default();
        let mut flags = Flags::default();
        let mut theme = Fields::default();
        let mut document = Props::new();
        let mut seen = [false; WORKBOOK_WRITE_TABLE.readable().len()];
        for (name, value) in props.iter() {
            let Some((i, entry)) = WORKBOOK_WRITE_TABLE.lookup(name.as_str()) else {
                document.push(name.reborrow(), value.reborrow());
                continue;
            };
            if std::mem::replace(&mut seen[i], true) {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a workbook property was assigned more than once",
                )
                .with_property_wire(entry.spec.name)
                .with_format(FileFormat::Xlsx));
            }
            entry
                .prepare(Operation::Set, value, |key, value| {
                    match (key, value) {
                        (Key::DateCompatibility, Some(Scalar::Bool(v))) => {
                            flags.date_compatibility = Some(v)
                        },
                        (Key::FilterPrivacy, Some(Scalar::Bool(v))) => {
                            flags.filter_privacy = Some(v)
                        },
                        (Key::LockStructure, Some(Scalar::Bool(v))) => {
                            flags.lock_structure = Some(v)
                        },
                        (Key::LockWindows, Some(Scalar::Bool(v))) => flags.lock_windows = Some(v),
                        (Key::ShowObjects, Some(Scalar::Token(v))) => {
                            flags.show_objects = Some(match v {
                                "all" => ShowObjects::All,
                                "placeholders" => ShowObjects::Placeholders,
                                "none" => ShowObjects::None,
                                _ => {
                                    return Err(Error::new(
                                        Code::InvalidValue,
                                        "invalid object visibility",
                                    ));
                                },
                            })
                        },
                        (Key::Date1904, Some(Scalar::Bool(v))) => update.date_1904 = Some(v),
                        (Key::FirstSheet, Some(Scalar::Int(v))) => {
                            if v as usize >= self.0.owner.len() {
                                return Err(Error::new(
                                    Code::InvalidValue,
                                    "firstSheet must name a sheet in the workbook",
                                ));
                            }
                            update.first_sheet = Some(v as u32);
                        },
                        (Key::CalculationMode, Some(Scalar::Token(v))) => {
                            update.calculation_mode = Some(match v {
                                "manual" => Mode::Manual,
                                "auto" => Mode::Automatic,
                                "autoExceptTables" => Mode::AutomaticExceptTables,
                                _ => {
                                    return Err(Error::new(
                                        Code::InvalidValue,
                                        "unknown calculation mode",
                                    ));
                                },
                            });
                        },
                        (Key::Iterate, Some(Scalar::Bool(v))) => calculation.iterate = Some(v),
                        (Key::Count, Some(Scalar::Int(v))) => calculation.count = Some(v as u32),
                        (Key::Delta, Some(Scalar::Number(v))) => calculation.delta = Some(v),
                        (Key::Precision, Some(Scalar::Bool(v))) => {
                            calculation.full_precision = Some(v)
                        },
                        (Key::Theme(i), Some(Scalar::Color(v))) => {
                            theme.colors[i] =
                                Some(crate::format::workbook::settings::theme_rgb(&v)?);
                        },
                        (Key::ThemeFont(i), Some(Scalar::Text(v))) => {
                            xlsx::workbook::settings::theme::validate_typeface(i, v)?;
                            theme.fonts[i] = Some(v.to_owned())
                        },
                        (Key::Application, Some(Scalar::Text(v))) => {
                            extended.application = Some(v.to_owned())
                        },
                        (Key::Pages, Some(Scalar::Int(v))) => extended.pages = Some(v as i32),
                        (Key::Words, Some(Scalar::Int(v))) => extended.words = Some(v as i32),
                        (Key::Characters, Some(Scalar::Int(v))) => {
                            extended.characters = Some(v as i32)
                        },
                        (Key::TotalTime, Some(Scalar::Int(v))) => {
                            extended.total_time = Some(v as i32)
                        },
                        _ => {
                            return Err(Error::new(Code::InvalidValue, "invalid workbook setting"));
                        },
                    }
                    Ok(())
                })
                .map_err(|error| error.with_format(FileFormat::Xlsx))?;
        }

        let document = (!document.is_empty())
            .then(|| metadata::admit(&document, FileFormat::Xlsx))
            .transpose()?;
        let maximum = limits.max_snapshot_bytes();
        let source = self.editor_for_write_with_snapshot_limit(maximum)?;
        let mut target = source.clone();
        let mut changed = false;
        let mut bytes = 0;
        if update != Update::default() || calculation != Calculation::default() {
            // All of these attributes belong to the same workbook part.
            // Retain one reversible patch, including when mode is present.
            let options = xlsx::EditOptions::default().with_max_retained_bytes(maximum);
            let commit = if calculation == Calculation::default() {
                source.set_workbook_settings(update, options)?
            } else {
                source.set_workbook_settings_with_calculation(update, calculation, options)?
            };
            changed = commit.diagnostics().changed();
            bytes = commit.patch().retained_bytes();
            target = commit.into_package();
        }
        let edit_theme =
            theme.colors.iter().any(Option::is_some) || theme.fonts.iter().any(Option::is_some);
        if edit_theme {
            let options =
                xlsx::EditOptions::default().with_max_retained_bytes(maximum.saturating_sub(bytes));
            let commit = target
                .set_theme_fields(theme.colors, theme.fonts, options)
                .map_err(|e| {
                    let error = Error::from(e);
                    if error.code() == Code::UnsupportedCapability
                        && matches!(target.has_theme(), Ok(false))
                        && let Some((key, _)) = props.iter().find(|(k, _)| {
                            k.as_str()
                                .get(..6)
                                .is_some_and(|s| s.eq_ignore_ascii_case("theme."))
                        })
                    {
                        return Error::new(
                            Code::UnsupportedProperty,
                            "cannot add a theme to this workbook",
                        )
                        .with_property(key.clone().into_owned())
                        .with_format(FileFormat::Xlsx);
                    }
                    error
                })?;
            changed |= commit.diagnostics().changed();
            bytes = bytes.saturating_add(commit.patch().retained_bytes());
            target = commit.into_package();
        }
        if flags != Flags::default() {
            let options =
                xlsx::EditOptions::default().with_max_retained_bytes(maximum.saturating_sub(bytes));
            let commit = target.set_workbook_flags(flags, options)?;
            changed |= commit.diagnostics().changed();
            bytes = bytes.saturating_add(commit.patch().retained_bytes());
            target = commit.into_package();
        }
        let app = extended != Extended::default();
        if app {
            let options =
                xlsx::EditOptions::default().with_max_retained_bytes(maximum.saturating_sub(bytes));
            let commit = target.set_extended_properties(extended, options)?;
            changed |= commit.diagnostics().changed();
            bytes = bytes.saturating_add(commit.patch().retained_bytes());
            target = commit.into_package();
        }
        let metadata = if let Some(fields) = &document {
            let (next, metadata, edited, retained) =
                apply_document(&target, fields, maximum.saturating_sub(bytes))?;
            bytes = bytes.saturating_add(retained);
            changed |= edited;
            target = next;
            Some(metadata)
        } else if app && changed {
            Some(target.metadata().map_err(native)?)
        } else {
            None
        };
        let after = if !changed {
            self.clone()
        } else if let Some(metadata) = metadata {
            self.adopt_metadata(target.clone(), metadata)
        } else {
            self.adopt_workbook(target.clone())
        };
        let mut commit = Commit::from_metadata(
            self,
            after,
            source,
            target,
            changed,
            props.len(),
            bytes,
            maximum,
        )?;
        commit.check_settings_ownership =
            flags != Flags::default() || calculation != Calculation::default() || edit_theme;
        Ok(commit)
    }

    fn set_metadata(
        &self,
        assignments: &Assignments,
        authored_operations: usize,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let source = self.editor_for_metadata_with_snapshot_limit(limits.max_snapshot_bytes())?;
        // Metadata editing does not use the worksheet native editor. Admit
        // the source-backed endpoint before promotion. Once promoted, the
        // common planner admits the exact source/target/patch projection
        // before it materializes any replacement XML; `Commit::from_metadata`
        // then checks the same endpoints defensively.
        let (target, metadata, changed, native_patch_bytes) =
            apply_document(&source, assignments, limits.max_snapshot_bytes())?;
        let after = if changed {
            self.adopt_metadata(target.clone(), metadata)
        } else {
            self.clone()
        };
        self.check_source_for_replay()?;
        Commit::from_metadata(
            self,
            after,
            source,
            target,
            changed,
            authored_operations,
            native_patch_bytes,
            limits.max_snapshot_bytes(),
        )
    }

    /// Adopt a metadata revision: [`Self::adopt_workbook`] with the new
    /// metadata.
    fn adopt_metadata(&self, workbook: xlsx::Package, metadata: Metadata) -> Self {
        let options = OpenOptions::new().retain_source(self.0.retain_source);
        Self(self.0.committed(Self::state(
            XlsxOwner::Eager(workbook),
            Extended {
                metadata,
                ..self.extended().clone()
            },
            self.0.metadata_repairs.clone(),
            &options,
            self.0.ooxml_limits,
        )))
    }
}

/// Create-time metadata: commit `metadata` to a fresh workbook.
pub(super) fn create(workbook: xlsx::Package, metadata: &Metadata) -> Result<Xlsx> {
    let unsupported_property = metadata::unsupported_field(metadata);
    let (workbook, metadata, _, _) =
        commit(&workbook, |value| *value = metadata.clone(), None, None)
            .map_err(|error| metadata::with_unsupported_property(error, unsupported_property))?;
    Ok(Xlsx::from_workbook(workbook, &OpenOptions::new())?.with_metadata(metadata))
}

impl Xlsx {
    fn with_metadata(&self, metadata: Metadata) -> Self {
        let XlsxOwner::Eager(workbook) = &self.0.owner else {
            return self.clone();
        };
        self.adopt_metadata(workbook.clone(), metadata)
    }
}

impl Xlsx {
    pub(crate) fn read_custom(&self, custom: &mut properties::Custom) -> Result<()> {
        match &self.0.owner {
            XlsxOwner::Source(book) => {
                metadata::source_custom(book.source_backed_package()?, FileFormat::Xlsx, custom)?
            },
            XlsxOwner::Eager(package) => properties::ooxml(custom, &package.custom_props()?),
        }
        self.check_source()?;
        Ok(())
    }
}
