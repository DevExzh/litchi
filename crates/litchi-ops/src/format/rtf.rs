//! Handle for Rich Text Format (`.rtf`) inputs.
//!
//! The handle retains the native immutable `Package`. Existing family views
//! borrow its advanced read-only model; unified editing can use the same owner.

pub(crate) mod breaks;
mod cell;
pub(crate) mod children;
mod document;
pub(crate) mod equation;
mod forms;
pub(crate) use forms::ALIASES as FORM_ALIASES;
mod inner;
pub(crate) mod links;
mod nav;
mod node;
mod ole;
mod paragraph;
pub(crate) use paragraph::ALIASES as PARAGRAPH_ALIASES;
mod parts;
mod properties;
mod revision;
mod scripts;
mod spec;
mod stories;
pub(crate) mod views;
pub(crate) mod write;

pub(crate) use nav::Nav;
pub use node::Node;
pub(crate) use node::{Props, look, number_format};
pub(crate) use parts::section_value;
pub use spec::Kind;
pub(crate) use spec::{ADDABLE, NOTE_PROPS, REMOVABLE, SECTION_PROPS, SETTABLE, SPEC, WRITE_GAPS};
pub(crate) use spec::{alignment_name, underline_name};
pub(crate) use stories::{is_header, slot, story_type};

use std::borrow::Cow;
use std::fmt;
use std::path::Path;
use std::sync::Arc;

use litchi_core::Metadata;
use litchi_core::metadata::Timestamp as CoreTimestamp;
use litchi_rtf::Package;
use litchi_rtf::leniency::ToleranceReport;
use litchi_rtf::raw::Tree;

use crate::transaction::SemanticLimits;
use crate::{IntoProps, OpenOptions, Result, TargetArg};

fn map_text_output_error<E: Into<crate::Error>>(
    error: litchi_core::TextOutputError<E>,
) -> litchi_core::TextOutputError<crate::Error> {
    use litchi_core::TextOutputError;
    let progress = error.progress();
    match error {
        TextOutputError::Document { source, progress } => TextOutputError::Document {
            source: source.into(),
            progress,
        },
        TextOutputError::Limit { limit, progress } => TextOutputError::Limit { limit, progress },
        TextOutputError::Sink { source, progress } => TextOutputError::Sink { source, progress },
        TextOutputError::NonDeterministicFragments {
            preflight_fragments,
            emitted_fragments,
            preflight_bytes,
            emitted_bytes,
            progress,
        } => TextOutputError::NonDeterministicFragments {
            preflight_fragments,
            emitted_fragments,
            preflight_bytes,
            emitted_bytes,
            progress,
        },
        _ => TextOutputError::Document {
            source: crate::Error::new(
                crate::Code::CorruptFile,
                "the text sink reported an unknown error",
            ),
            progress,
        },
    }
}

/// An opened RTF document. Cheap to clone (one `Arc` bump); `Send + Sync`.
#[derive(Clone)]
pub struct Rtf(Arc<RtfState>);

#[derive(Clone)]
struct RtfState {
    edit_warning: Option<Arc<crate::Error>>,
    origin: Option<Arc<Path>>,
    /// The native immutable owner, including retained open policies.
    package: Package,
    breaks: std::sync::OnceLock<Vec<(usize, litchi_rtf::edit::BreakKind)>>,
    lists: std::sync::OnceLock<write::lists::Catalog>,
    /// Shared with the documents of the headers and footers.
    style_names: Arc<std::sync::OnceLock<Vec<usize>>>,
    /// The documents of the headers, footers and notes that were read.
    stories: Arc<std::sync::OnceLock<stories::Documents>>,
    inner_tables: std::sync::OnceLock<Arc<inner::Index>>,
    ole: ole::Descriptions,
    cell_paths: std::sync::OnceLock<Arc<cell::Paths>>,
}

const fn assert_handle<T: Send + Sync + Clone>() {}
const _: () = {
    assert_handle::<Rtf>();
    assert!(size_of::<Rtf>() == size_of::<usize>());
};

impl Rtf {
    pub(crate) fn edit_warning(&self) -> Option<&crate::Error> {
        self.0.edit_warning.as_deref()
    }

    /// Stream native RTF text through the leaf's bounded writer.
    pub(crate) fn write_text_to<W: std::io::Write + ?Sized>(
        &self,
        output: &mut W,
        options: litchi_core::TextOutputOptions<'_>,
    ) -> std::result::Result<
        litchi_core::TextOutputReport,
        litchi_core::TextOutputError<crate::Error>,
    > {
        self.0
            .package
            .write_text_to(output, options)
            .map_err(map_text_output_error)
    }

    pub(crate) fn with_origin(mut self, origin: Option<Arc<Path>>) -> Self {
        Arc::make_mut(&mut self.0).origin = origin;
        self
    }

    pub(crate) fn origin(&self) -> Option<&Arc<Path>> {
        self.0.origin.as_ref()
    }

    /// A header or footer that shares the tables of this file.
    fn with_view(&self, package: Package) -> Self {
        Self(Arc::new(RtfState {
            edit_warning: None,
            breaks: Default::default(),
            lists: Default::default(),
            style_names: Arc::clone(&self.0.style_names),
            stories: Default::default(),
            inner_tables: Default::default(),
            ole: Default::default(),
            cell_paths: Default::default(),
            origin: None,
            package,
        }))
    }

    /// Adopt the immutable native endpoint produced by one checked edit.
    ///
    /// The package carries the native open options and source retention policy
    /// through the edit.  The facade sidecar is copied separately so an edit
    /// keeps saving to the same origin as its input.
    pub(crate) fn with_package(&self, package: Package) -> Self {
        Self(Arc::new(RtfState {
            edit_warning: None,
            breaks: Default::default(),
            lists: Default::default(),
            style_names: Default::default(),
            stories: Default::default(),
            inner_tables: Default::default(),
            ole: Default::default(),
            cell_paths: Default::default(),
            origin: self.0.origin.clone(),
            package,
        }))
    }

    /// Build the bounded validation inventory from the opened package.
    ///
    /// The package retains the caller's native [`litchi_rtf::OpenOptions`],
    /// so this owner route never replaces its limits with a fresh default.
    pub(crate) fn validation_report(&self) -> litchi_rtf::ValidationReport {
        self.0.package.validation_report()
    }

    /// Whether two handles retain the same immutable native snapshot.
    pub(crate) fn same_snapshot(&self, other: &Self) -> bool {
        self.0.package.same_snapshot(&other.0.package)
    }

    /// Whether two handles serialize to the same exact RTF artifact.
    pub(crate) fn same_content(&self, other: &Self) -> Result<bool> {
        Ok(
            self.same_snapshot(other)
                || self.0.package.to_bytes()? == other.0.package.to_bytes()?,
        )
    }

    /// RTF packages retain their immutable source and native edit options.
    /// There is no external source revision to fence at this layer.
    pub(crate) fn check_source(&self) -> Result<()> {
        Ok(())
    }

    /// Admit a native RTF edit before a unified transaction starts.
    pub(crate) fn admit_edit(&self) -> Result<()> {
        self.check_source()
    }

    /// Set paragraph properties using the default unified limits.
    pub(crate) fn set<'p, 'v>(
        &self,
        target: TargetArg<'p>,
        props: impl IntoProps<'v>,
    ) -> Result<write::Commit> {
        let limits = SemanticLimits::default();
        self.set_with_limits(target, props, &limits)
    }

    /// Set paragraph properties through one bounded native RTF transaction.
    pub(crate) fn set_with_limits<'p, 'v>(
        &self,
        target: TargetArg<'p>,
        props: impl IntoProps<'v>,
        limits: &SemanticLimits,
    ) -> Result<write::Commit> {
        write::set_with_limits(self, target, props, limits)
    }

    /// Add one paragraph directly under the main body through a bounded native
    /// lifecycle edit.
    pub(crate) fn add<'p, 'n>(
        &self,
        parent: crate::path::PathArg<'p>,
        node: crate::NewNode<'n>,
    ) -> Result<(write::Commit, crate::path::Path<'static>)> {
        self.add_with_limits(parent, node, &SemanticLimits::default())
    }

    /// Add one paragraph with the caller's transaction limits.
    pub(crate) fn add_with_limits<'p, 'n>(
        &self,
        parent: crate::path::PathArg<'p>,
        node: crate::NewNode<'n>,
        limits: &SemanticLimits,
    ) -> Result<(write::Commit, crate::path::Path<'static>)> {
        write::add_with_limits(self, parent, node, limits)
    }

    /// Remove one paragraph or every paragraph selected by a scoped query.
    pub(crate) fn remove<'p>(&self, target: TargetArg<'p>) -> Result<write::Commit> {
        let limits = SemanticLimits::default();
        self.remove_with_limits(target, &limits)
    }

    /// Remove selected body paragraphs through one bounded native transaction.
    pub(crate) fn remove_with_limits<'p>(
        &self,
        target: TargetArg<'p>,
        limits: &SemanticLimits,
    ) -> Result<write::Commit> {
        write::remove_with_limits(self, target, limits)
    }

    /// Move one ordinary main-story paragraph to a final body position.
    pub(crate) fn move_to<'p, 'q>(
        &self,
        path: crate::path::PathArg<'p>,
        placement: crate::Placement<'q>,
    ) -> Result<write::Commit> {
        let limits = SemanticLimits::default();
        self.move_to_with_limits(path, placement, &limits)
    }

    /// Move one paragraph with the caller's target, staging and snapshot limits.
    pub(crate) fn move_to_with_limits<'p, 'q>(
        &self,
        path: crate::path::PathArg<'p>,
        placement: crate::Placement<'q>,
        limits: &SemanticLimits,
    ) -> Result<write::Commit> {
        write::move_to_with_limits(self, path, placement, limits)
    }

    /// Exchange two ordinary main-story paragraphs through one bounded native
    /// lifecycle edit.
    pub(crate) fn swap<'p, 'q>(
        &self,
        left: crate::path::PathArg<'p>,
        right: crate::path::PathArg<'q>,
    ) -> Result<write::Commit> {
        self.swap_with_limits(left, right, &SemanticLimits::default())
    }

    /// Exchange two paragraphs with the caller's target, staging and snapshot
    /// limits.
    pub(crate) fn swap_with_limits<'p, 'q>(
        &self,
        left: crate::path::PathArg<'p>,
        right: crate::path::PathArg<'q>,
        limits: &SemanticLimits,
    ) -> Result<write::Commit> {
        write::swap_with_limits(self, left, right, limits)
    }

    pub(crate) fn write_to(&self, sink: impl std::io::Write) -> Result<()> {
        self.0
            .package
            .write_to(sink)
            .map_err(|error| crate::Error::from(error).with_format(litchi_core::FileFormat::Rtf))
    }

    pub(crate) fn save_to(&self, path: &Path, options: &crate::SaveOptions) -> Result<u64> {
        let overwrite = match options.overwrite {
            crate::Overwrite::Replace => litchi_rtf::save::Overwrite::Replace,
            crate::Overwrite::Refuse => litchi_rtf::save::Overwrite::Refuse,
        };
        let policy = litchi_rtf::save::Options::new()
            .durability(options.durability)
            .overwrite(overwrite);
        self.0
            .package
            .save_with_options(path, policy)
            .map_err(|error| crate::Error::from(error).with_format(litchi_core::FileFormat::Rtf))
    }

    /// Adopt a fresh native package without a detector or serialization round trip.
    pub(crate) fn create(options: &crate::CreateOptions) -> Result<Self> {
        use crate::{Code, Conformance, Error, Flavor};
        let reason = if options.flavor_value() != Flavor::Document {
            Some("RTF template creation is not supported")
        } else if options.conformance_value() == Conformance::Strict {
            Some("RTF does not support OOXML Strict conformance")
        } else {
            None
        };
        if let Some(reason) = reason {
            return Err(Error::new(Code::UnsupportedCapability, reason)
                .with_format(litchi_core::FileFormat::Rtf)
                .with_suggestion("use default CreateOptions for an ordinary empty RTF document"));
        }
        let package = Package::new()?;
        let file = Self(Arc::new(RtfState {
            edit_warning: None,
            breaks: Default::default(),
            lists: Default::default(),
            style_names: Default::default(),
            stories: Default::default(),
            inner_tables: Default::default(),
            ole: Default::default(),
            cell_paths: Default::default(),
            package,
            origin: None,
        }));
        if let Some(metadata) = options.metadata_value() {
            return write::metadata::create(file, metadata.clone());
        }
        Ok(file)
    }

    /// Parses the RTF bytes detection retained (`DetectedFormat::Rtf`): plain,
    /// literal code-page, and compressed (LZFu/MELA) transports alike.
    ///
    /// Every facade route (path, bytes, reader) reaches RTF through these
    /// detected bytes, so this is the only constructor. Native source limits
    /// and repair policy apply in addition to the detection input ceiling.
    pub(crate) fn from_bytes(bytes: Vec<u8>, options: &OpenOptions) -> Result<Self> {
        let package =
            Package::from_owned_bytes_with_options(bytes, options.rtf_options.unwrap_or_default())?;
        Ok(Self(Arc::new(RtfState {
            edit_warning: None,
            breaks: Default::default(),
            lists: Default::default(),
            style_names: Default::default(),
            stories: Default::default(),
            inner_tables: Default::default(),
            ole: Default::default(),
            cell_paths: Default::default(),
            package,
            origin: None,
        })))
    }

    /// The document's plain text.
    ///
    /// # Errors
    ///
    /// None today; the text was decoded at open. The `Result` keeps the
    /// read surface uniform across formats.
    pub fn text(&self) -> Result<String> {
        Ok(self.0.package.text().to_owned())
    }

    /// The number of body paragraphs.
    ///
    /// # Errors
    ///
    /// None today; see [`Self::text`].
    pub fn paragraph_count(&self) -> Result<usize> {
        Ok(self.0.package.paragraph_count())
    }

    /// Document properties projected from the `\info` group and the
    /// `\generator` destination. Always `Some` for RTF.
    ///
    /// # Errors
    ///
    /// None today; see [`Self::text`].
    pub fn metadata(&self) -> Result<Option<Metadata>> {
        Ok(Some(metadata(self.0.package.raw())))
    }

    /// Everything the reader repaired while parsing, which happens entirely
    /// at open.
    ///
    /// # Errors
    ///
    /// None today; see [`Self::text`].
    pub fn tolerance_report(&self) -> Result<ToleranceReport> {
        Ok(self.0.package.tolerance_report().clone())
    }

    #[cfg(feature = "markdown")]
    pub(crate) fn picture_offset(&self, index: usize) -> Option<usize> {
        self.0.package.picture_body_offset(index)
    }

    pub(crate) fn package(&self) -> &Package {
        &self.0.package
    }

    /// The retained leaf owner, for the crate's family views.
    pub(crate) fn document(&self) -> &Tree<'static> {
        self.0.package.raw()
    }
}

impl fmt::Debug for Rtf {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.debug_struct("Rtf").finish_non_exhaustive()
    }
}

fn timestamp_to_naive(timestamp: Option<litchi_rtf::metadata::Timestamp>) -> Option<CoreTimestamp> {
    let t = timestamp?;
    let second = t.second.unwrap_or(0);
    if second > 59 {
        return None;
    }
    litchi_core::metadata::WallTime {
        year: t.year?,
        month: t.month?.try_into().ok()?,
        day: t.day?.try_into().ok()?,
        hour: t.hour.unwrap_or(0).try_into().ok()?,
        minute: t.minute.unwrap_or(0).try_into().ok()?,
        second: second.try_into().ok()?,
        nanosecond: 0,
    }
    .unzoned()
}

/// The facade's RTF metadata projection (`litchi::document::doc`), moved
/// verbatim.
fn metadata(document: &Tree<'_>) -> Metadata {
    let info = document.info();
    let text = |value: Option<&str>| value.map(str::to_owned);
    Metadata {
        title: text(info.title.as_deref()),
        subject: text(info.subject.as_deref()),
        author: text(info.author.as_deref()),
        keywords: info
            .keywords
            .as_deref()
            .map(litchi_core::metadata::keywords::split)
            .unwrap_or_default(),
        description: text(info.document_comment.as_deref().or(info.comment.as_deref())),
        identifier: info.id.map(|value| value.to_string()),
        language: None,
        template: None,
        last_modified_by: text(info.operator.as_deref()),
        revision: info.version.map(|value| value.to_string()),
        created: timestamp_to_naive(info.creation_timestamp),
        modified: timestamp_to_naive(info.revision_timestamp),
        page_count: info.pages,
        word_count: info.words,
        character_count: info.characters,
        character_count_with_spaces: info.characters_with_spaces,
        editing_time_minutes: info.editing_time,
        application: document
            .generator()
            .map(|generator| generator.value.to_string()),
        category: text(info.category.as_deref()),
        company: text(info.company.as_deref()),
        manager: text(info.manager.as_deref()),
        content_status: None,
        content_type: None,
        version: info.revision.map(|value| value.to_string()),
        last_printed: timestamp_to_naive(info.print_timestamp),
        last_backup: timestamp_to_naive(info.backup_timestamp),
        hyperlink_base: text(info.hyperlink_base.as_deref()),
        security: None,
        codepage: None,
    }
}

pub(crate) fn level_text(text: &str) -> Cow<'_, str> {
    if !text.bytes().any(|b| b <= 8) {
        return Cow::Borrowed(text);
    }
    let mut label = String::with_capacity(text.len() + 2);
    for ch in text.chars() {
        if ch <= '\x08' {
            label.push('%');
            label.push(char::from(b'1' + ch as u8));
        } else {
            label.push(ch);
        }
    }
    Cow::Owned(label)
}

#[cfg(test)]
mod tests;
