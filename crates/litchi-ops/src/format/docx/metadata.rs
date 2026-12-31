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
use super::write::{Commit, Publish, WorkEdit};
use super::{Docx, DocxOwner};
use crate::error::{Code, Error, Result};
use crate::format::metadata;
use crate::node::properties;
use crate::props::Props;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

enum Group {
    Metadata,
    Defaults,
    Settings,
    Theme,
    Layout,
}

fn group(key: &str) -> Group {
    if key.eq_ignore_ascii_case("locale")
        || key
            .get(.."docDefaults.".len())
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("docDefaults."))
    {
        Group::Defaults
    } else if super::settings::lookup(key).is_some() {
        Group::Settings
    } else if super::layout::is_key(key) {
        Group::Layout
    } else if super::theme::is_key(key) {
        Group::Theme
    } else {
        Group::Metadata
    }
}

/// Preserve order within each group so a general font can be followed
/// by individual slot overrides.
#[derive(Default)]
struct RootProps<'a> {
    metadata: Props<'a>,
    defaults: Props<'a>,
    settings: Props<'a>,
    theme: Props<'a>,
    layout: Props<'a>,
}

impl<'a> RootProps<'a> {
    fn split(props: Props<'a>) -> Self {
        let mut groups = Self::default();
        for (key, value) in props {
            let target = match group(key.as_str()) {
                Group::Defaults => &mut groups.defaults,
                Group::Settings => &mut groups.settings,
                Group::Theme => &mut groups.theme,
                Group::Layout => &mut groups.layout,
                Group::Metadata => &mut groups.metadata,
            };
            target.push(key, value);
        }
        groups
    }
}

impl Docx {
    /// Root and metadata writes are barriers to paragraph/run coalescing.
    pub(super) fn is_property_set(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
        metadata::is_target(target) || (metadata::is_root(target) && !props.is_empty())
    }

    pub(super) fn set_root<O: Publish>(
        &self,
        props: Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<O> {
        if props
            .iter()
            .all(|(key, _)| matches!(group(key.as_str()), Group::Metadata))
        {
            return O::metadata(self, &props, limits.max_snapshot_bytes());
        }
        let mut groups = RootProps::split(props);
        let layout = std::mem::take(&mut groups.layout);
        if layout.is_empty() {
            return self.set_root_parts(groups, limits).map(O::from_commit);
        }
        let budget = limits.max_snapshot_bytes();
        if groups.metadata.is_empty()
            && groups.defaults.is_empty()
            && groups.theme.is_empty()
            && groups.settings.is_empty()
        {
            return self.set_layout(layout, budget).map(O::from_commit);
        }
        // Check layout against the original policy, before a setting such
        // as trackRevisions can affect editing the main story.
        let main = self.set_layout(layout, budget)?;
        let parts = main.file().set_root_parts(groups, limits)?;
        Ok(O::from_commit(main.with_parts(parts)))
    }

    /// Stage every non-metadata group on the same owning editor. Apply
    /// metadata to its private candidate before adopting a single endpoint.
    fn set_root_parts(&self, groups: RootProps<'_>, limits: &SemanticLimits) -> Result<Commit> {
        self.edit_policy()?;
        let options = litchi_docx::document::EditOptions::default()
            .max_snapshot_bytes(limits.max_snapshot_bytes());
        let mut edit = Box::new(self.property_package()?.edit_with_options(options)?);
        let defaults = (!groups.defaults.is_empty())
            .then(|| self.prepare_defaults(&groups.defaults))
            .transpose()?;
        super::settings::stage(&mut edit, &groups.settings, defaults, limits)?;
        if !groups.theme.is_empty() {
            self.stage_theme(&mut edit, &groups.theme)?;
        }
        if groups.metadata.is_empty() {
            return WorkEdit::Eager(edit).commit(self);
        }

        // The transaction keeps the native graph patch and compares metadata
        // at the two package endpoints. No intermediate handle is exposed.
        let staged = edit.stage()?;
        let diagnostics = staged.diagnostics();
        let (package, patch) = staged.into_parts();
        let assignments = admit_metadata(&groups.metadata)?;
        let mut package = apply_metadata(&package, &assignments)?.into_package();
        if !self.0.grouped
            && let Some(checked) = package.finish_staged_stories()?
        {
            package = checked;
        }
        Ok(Commit::from_parts(
            self.adopt_eager_package(package),
            patch,
            diagnostics,
        ))
    }

    fn prepare_defaults(&self, props: &Props<'_>) -> Result<litchi_docx::styles::Defaults> {
        let mut defaults = super::parts::styles(self)?
            .map(|catalog| catalog.document_defaults())
            .transpose()?
            .unwrap_or_default();
        let mut locale = false;
        for (key, value) in props.iter() {
            let name = key.as_str();
            if name.eq_ignore_ascii_case("locale") {
                if locale {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "assign the default language only once",
                    )
                    .with_property_wire(name));
                }
                locale = true;
                if value.as_text().is_some_and(|s| !valid_locale(s)) {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "expected a language tag or hexadecimal language identifier",
                    )
                    .with_property_wire(name));
                }
            }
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
        Ok(defaults)
    }

    pub(super) fn property_package(&self) -> Result<litchi_docx::Package> {
        if self.signature() == crate::format::signature::Signature::RemovalAuthorized {
            return self.unsigned_package();
        }
        match self.owner() {
            DocxOwner::Eager(package) => Ok(package.clone()),
            DocxOwner::Source(package) => self.promoted(package),
        }
    }

    /// Commit the admitted document-property assignments of `props`; the
    /// handle's own edit policy applies (a signed document, one opened
    /// without its source, an authorized signature removal).
    fn commit_metadata(&self, props: &Props<'_>) -> Result<Docx> {
        self.edit_policy()?;
        let assignments = admit_metadata(props)?;
        let package = self.property_package()?;
        let commit = apply_metadata(&package, &assignments)?;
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

fn admit_metadata(props: &Props<'_>) -> Result<metadata::Assignments> {
    let assignments = metadata::admit(props, FileFormat::Docx)?;
    if let Some(key) = assignments.unsupported_property() {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "the format cannot store this metadata field",
        )
        .with_property_wire(key)
        .with_format(FileFormat::Docx));
    }
    Ok(assignments)
}

fn apply_metadata(
    package: &litchi_docx::Package,
    assignments: &metadata::Assignments,
) -> Result<litchi_docx::metadata::Commit> {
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
    edit.commit().map_err(native)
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

impl Docx {
    pub(crate) fn read_properties(
        &self,
        data: &mut litchi_core::Metadata,
        custom: &mut properties::Custom,
    ) -> Result<()> {
        match self.owner() {
            DocxOwner::Eager(package) => {
                if let Some(app) = self.app_props()? {
                    app.project_into(data);
                }
                if !custom.skip {
                    properties::ooxml(custom, package.custom_props());
                }
            },
            DocxOwner::Source(package) => {
                let source = match self.0.property_source.as_deref() {
                    Some(source) => source,
                    None => package.source_backed_package()?,
                };
                *data = metadata::with_source_app_props(std::mem::take(data), source);
                if !custom.skip {
                    metadata::source_custom(source, FileFormat::Docx, custom)?;
                }
            },
        }
        self.owner().check_source()
    }
}

pub(crate) fn valid_locale(text: &str) -> bool {
    if text.len() == 4 && text.bytes().all(|c| c.is_ascii_hexdigit()) {
        return true;
    }
    let mut parts = text.split('-');
    let first = parts.next().unwrap_or_default();
    text.len() <= 255
        && ((2..=8).contains(&first.len()) || (first.eq_ignore_ascii_case("x") && text.len() > 1))
        && first.bytes().all(|c| c.is_ascii_alphabetic())
        && parts.all(|p| (1..=8).contains(&p.len()) && p.bytes().all(|c| c.is_ascii_alphanumeric()))
}

impl Docx {
    pub(crate) fn dump_locale(&self) -> Result<Option<String>> {
        let Some(styles) = super::parts::styles(self)? else {
            return Ok(None);
        };
        if memchr::memmem::find(styles.xml(), b"lang").is_none() {
            return Ok(None);
        }
        Ok(styles
            .document_defaults()?
            .run
            .language
            .and_then(|l| l.latin))
    }
}
