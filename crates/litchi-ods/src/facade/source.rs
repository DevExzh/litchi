//! Immutable, positional-source ODS reads and focused existing-cell edits.
//!
//! [`SourceBackedSpreadsheet`] retains a ZIP index and validated semantic XML
//! while unrelated package members stay cold until selected. Focused ordinary
//! existing-cell and direct-hyperlink edits publish through the source-backed
//! `content.xml` path;
//! callers explicitly call [`SourceBackedSpreadsheet::materialize`] before
//! entering the complete immutable [`crate::Package`] boundary.

use std::{
    fmt,
    io::Write,
    sync::{
        Arc, OnceLock,
        atomic::{AtomicUsize, Ordering},
    },
};

#[cfg(any(unix, windows))]
use litchi_core::FileSource;
use litchi_core::{
    Error as CoreError, Metadata, ReadAt, Result as CoreResult, SequentialTextWriter,
    SourceVersion, TextObjectKind, TextOutputError, TextOutputOptions, TextOutputReport,
};
use litchi_odf_common::{Error as OdfError, OpenOptions, XmlStreamLimits};
use litchi_odf_common::{
    core::{
        SourceBackedPackage, SourceContentPublicationError, SourceContentPublicationOptions,
        SourceContentPublicationReport, private::ContentDocumentValidator, validate_content_part,
    },
    package::{is_media_path, resolve_package_path},
};
#[cfg(any(unix, windows))]
use std::path::Path;
use zeroize::Zeroizing;

type FamilyResult<T> = Result<T, OdfError>;

use super::CellSelector;
use crate::{
    model::names::Definition,
    settings::Settings,
    worksheet::{CellView, Sheet},
};

const ODF_SPREADSHEET: &str = "application/vnd.oasis.opendocument.spreadsheet";
const BODY_MARKER: &str = "<office:spreadsheet";
const FAMILY_NAME: &str = "ODS";

/// ODS access over an immutable positional source.
///
/// Opening validates the ZIP archive, MIME member, manifest, content root,
/// and worksheet graph, then retains only the required XML projections.
/// Package members such as pictures and embedded objects are read only when
/// selected through [`Self::member_data`] or [`Self::media_data`].  Every
/// public operation checks the captured [`SourceVersion`] and reports
/// [`CoreError::SourceChanged`] when the source no longer identifies the same
/// snapshot. [`Self::edit_cells`] adds a narrow existing-cell transaction
/// without materializing the complete package.
pub struct SourceBackedSpreadsheet {
    pub(crate) package: Arc<SourceBackedPackage>,
    source: Arc<dyn ReadAt>,
    pub(crate) source_version: SourceVersion,
    pub(super) content_xml: Arc<str>,
    pub(super) styles_xml: Option<Arc<str>>,
    definitions: Vec<Definition>,
    pub(super) sheets: Arc<[Sheet]>,
    columns: crate::worksheet::codec::ColumnDefaults,
    metadata: crate::metadata::Snapshot,
    settings: Option<Settings>,
    cell_queries: AtomicUsize,
    cell_locator: OnceLock<Option<super::cell_locator::CellLocator>>,
    edit_protection: OnceLock<(bool, Vec<String>)>,
    content_layout: OnceLock<crate::worksheet::package::ContentLayout>,
    /// Package repairs followed by the content repairs of the open parse.
    tolerance: litchi_odf_common::leniency::ToleranceReport,
    /// The caller-selected raw XML policy retained by this source owner.
    xml_limits: XmlStreamLimits,
    /// Whether `content_xml` is a committed replacement of the source's
    /// `content.xml` member rather than the member itself.
    replaced: bool,
    /// The committed `content.xml` of a source-backed edit, published when
    /// this spreadsheet is written; reads parse it once.
    deferred: Option<Arc<Deferred>>,
}

/// The pending `content.xml` of a committed source-backed spreadsheet.
pub(crate) struct Deferred {
    content_xml: Arc<str>,
    projection: OnceLock<SourceBackedSpreadsheet>,
}

impl fmt::Debug for SourceBackedSpreadsheet {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("SourceBackedSpreadsheet")
            .field("source_version", &self.source_version)
            .field("sheets", &self.sheets.len())
            .field("definitions", &self.definitions.len())
            .finish_non_exhaustive()
    }
}

impl SourceBackedSpreadsheet {
    /// Open an ODS spreadsheet from a regular filesystem file without slurping it.
    ///
    /// # Errors
    ///
    /// Returns [`litchi_odf_common::Error::Limit`] for an exceeded dimension
    /// and [`litchi_odf_common::Error::Core`] for I/O or validation failures.
    #[cfg(any(unix, windows))]
    pub fn open(path: impl AsRef<Path>) -> Result<Self, OdfError> {
        Self::open_with_options(path, OpenOptions::new())
    }

    /// Open an ODS spreadsheet from a filesystem file under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    #[cfg(any(unix, windows))]
    pub fn open_with_options(
        path: impl AsRef<Path>,
        options: OpenOptions,
    ) -> Result<Self, OdfError> {
        Self::from_read_at_with_options(file_source(path)?, options)
    }

    /// Open password-protected an ODS spreadsheet from a filesystem file.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    #[cfg(any(unix, windows))]
    pub fn open_with_password(
        path: impl AsRef<Path>,
        password: impl Into<String>,
    ) -> Result<Self, OdfError> {
        Self::open_with_password_and_options(path, password, OpenOptions::new())
    }

    /// Open password-protected an ODS spreadsheet from a filesystem file under
    /// caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    #[cfg(any(unix, windows))]
    pub fn open_with_password_and_options(
        path: impl AsRef<Path>,
        password: impl Into<String>,
        options: OpenOptions,
    ) -> Result<Self, OdfError> {
        let mut password = Zeroizing::new(password.into());
        let source = file_source(path)?;
        Self::from_read_at_with_password_and_options(
            source,
            std::mem::take(&mut *password),
            options,
        )
    }

    /// Open an ODS spreadsheet from a caller-provided positional source.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_read_at(source: Arc<dyn ReadAt>) -> Result<Self, OdfError> {
        Self::from_read_at_with_options(source, OpenOptions::new())
    }

    /// Open an ODS spreadsheet from a positional source under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_read_at_with_options(
        source: Arc<dyn ReadAt>,
        options: OpenOptions,
    ) -> Result<Self, OdfError> {
        Self::from_read_at_inner(source, options, None)
    }

    /// Open password-protected an ODS spreadsheet from a caller-provided positional
    /// source.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_read_at_with_password(
        source: Arc<dyn ReadAt>,
        password: impl Into<String>,
    ) -> Result<Self, OdfError> {
        Self::from_read_at_with_password_and_options(source, password, OpenOptions::new())
    }

    /// Open password-protected an ODS spreadsheet from a positional source under
    /// caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_read_at_with_password_and_options(
        source: Arc<dyn ReadAt>,
        password: impl Into<String>,
        options: OpenOptions,
    ) -> Result<Self, OdfError> {
        let mut password = Zeroizing::new(password.into());
        Self::from_read_at_inner(source, options, Some(std::mem::take(&mut *password)))
    }

    fn from_read_at_inner(
        source: Arc<dyn ReadAt>,
        options: OpenOptions,
        password: Option<String>,
    ) -> Result<Self, OdfError> {
        let limits = options.source_limits_value();
        let package = match password {
            Some(password) => {
                let mut password = Zeroizing::new(password);
                SourceBackedPackage::from_read_at_with_password_and_options(
                    Arc::clone(&source),
                    std::mem::take(&mut *password),
                    OpenOptions::new().source_limits(limits),
                )?
            },
            None => SourceBackedPackage::from_read_at_with_options(
                Arc::clone(&source),
                OpenOptions::new().source_limits(limits),
            )?,
        };
        check_semantic_part_sizes(&package, options.semantic_limits_value())?;
        Ok(Self::from_package(
            source,
            package,
            options.xml_limits_value(),
        )?)
    }

    fn from_package(
        source: Arc<dyn ReadAt>,
        package: SourceBackedPackage,
        xml_limits: XmlStreamLimits,
    ) -> CoreResult<Self> {
        let source_version = package.source_version()?;
        let parsed = (|| {
            let mimetype = package.mimetype()?;
            if mimetype != ODF_SPREADSHEET {
                return Err(CoreError::InvalidFormat(format!(
                    "expected {FAMILY_NAME} package MIME type '{ODF_SPREADSHEET}', found '{mimetype}'"
                )));
            }

            ContentDocumentValidator::check_materialized_size(
                package.member_materialized_size("content.xml")?,
                FAMILY_NAME,
            )?;
            let mut content_xml =
                String::from_utf8(package.get_file("content.xml")?).map_err(|error| {
                    CoreError::InvalidFormat(format!(
                        "{FAMILY_NAME} content.xml is not UTF-8: {error}"
                    ))
                })?;
            let doctype =
                litchi_odf_common::core::private::neutralize_prologue_doctype(&mut content_xml);
            validate_content_part(&content_xml, BODY_MARKER, FAMILY_NAME)?;
            let open_parse = crate::open_parse::OpenParse::run(&content_xml, xml_limits)?;
            let styles_xml = if package.has_file("styles.xml")? {
                Some(
                    String::from_utf8(package.get_file("styles.xml")?).map_err(|error| {
                        CoreError::InvalidFormat(format!(
                            "{FAMILY_NAME} styles.xml is not UTF-8: {error}"
                        ))
                    })?,
                )
            } else {
                None
            };

            let metadata_source = if package.has_file("meta.xml")? {
                Some(
                    String::from_utf8(package.get_file("meta.xml")?).map_err(|error| {
                        CoreError::InvalidFormat(format!(
                            "{FAMILY_NAME} meta.xml is not UTF-8: {error}"
                        ))
                    })?,
                )
            } else {
                None
            };
            let metadata = crate::metadata::Snapshot::from_source(metadata_source, xml_limits)?;
            let (settings, outputs) = open_parse.finish()?;
            // The location spans are validated by the fused parse (including
            // the semantic/XML disagreement check) but are not retained by
            // the source-backed facade, exactly as the previous
            // `Snapshot::from_content_xml` projection discarded them.
            let crate::open_parse::OpenOutputs {
                location: _location,
                definitions,
                sheets,
                columns,
                tolerance: content_tolerance,
            } = outputs;
            Ok((
                content_xml,
                styles_xml,
                definitions,
                sheets,
                columns,
                metadata,
                settings,
                (doctype, content_tolerance),
            ))
        })();
        let (
            content_xml,
            styles_xml,
            definitions,
            sheets,
            columns,
            metadata,
            settings,
            (doctype, content_tolerance),
        ) = prefer_current(source.as_ref(), source_version, parsed)?;
        let mut tolerance = package.tolerance_report().clone();
        if doctype {
            tolerance.record(
                litchi_odf_common::leniency::ContentDefect::DoctypeDeclaration,
                0,
            );
        }
        tolerance.append(&content_tolerance);

        Ok(Self {
            package: Arc::new(package),
            source,
            source_version,
            content_xml: Arc::from(content_xml),
            styles_xml: styles_xml.map(Arc::from),
            definitions,
            sheets: Arc::from(sheets),
            columns,
            metadata,
            settings,
            cell_queries: AtomicUsize::new(0),
            cell_locator: OnceLock::new(),
            edit_protection: OnceLock::new(),
            content_layout: OnceLock::new(),
            tolerance,
            xml_limits,
            replaced: false,
            deferred: None,
        })
    }

    /// A share of this spreadsheet's source, retained parts and projection,
    /// with fresh caches.
    pub(crate) fn share(&self) -> Self {
        Self {
            package: Arc::clone(&self.package),
            source: Arc::clone(&self.source),
            source_version: self.source_version,
            content_xml: Arc::clone(&self.content_xml),
            styles_xml: self.styles_xml.clone(),
            definitions: self.definitions.clone(),
            sheets: Arc::clone(&self.sheets),
            columns: self.columns.clone(),
            metadata: self.metadata.clone(),
            settings: self.settings.clone(),
            cell_queries: AtomicUsize::new(0),
            cell_locator: OnceLock::new(),
            edit_protection: OnceLock::new(),
            content_layout: OnceLock::new(),
            tolerance: self.tolerance.clone(),
            xml_limits: self.xml_limits,
            replaced: self.replaced,
            deferred: self.deferred.clone(),
        }
    }

    /// The spreadsheet that serves reads and edits: the parsed projection of
    /// a committed `content.xml`, or `self`.
    ///
    /// A committed spreadsheet parses its `content.xml` on first use, once;
    /// a caller that only writes it never pays the parse.
    pub(crate) fn effective(&self) -> CoreResult<&Self> {
        let Some(deferred) = &self.deferred else {
            return Ok(self);
        };
        if let Some(projection) = deferred.projection.get() {
            return Ok(projection);
        }
        let projection = self.reparsed(Arc::clone(&deferred.content_xml))?;
        Ok(deferred.projection.get_or_init(|| projection))
    }

    /// The `content.xml` this spreadsheet writes.
    pub(crate) fn written_content_xml(&self) -> &Arc<str> {
        match &self.deferred {
            Some(deferred) => &deferred.content_xml,
            None => &self.content_xml,
        }
    }

    /// Whether this spreadsheet writes the source's own `content.xml` member.
    fn is_pristine(&self) -> bool {
        self.deferred.is_none() && !self.replaced
    }

    /// The same source with `content_xml` as its committed `content.xml`,
    /// validated by the caller; its projection is parsed on first read.
    pub(crate) fn with_content(&self, content_xml: Arc<str>) -> Self {
        let mut committed = self.share();
        committed.deferred = Some(Arc::new(Deferred {
            content_xml,
            projection: OnceLock::new(),
        }));
        committed
    }

    /// The projection of `content_xml` over this spreadsheet's source and
    /// its retained `styles.xml` and `meta.xml`.
    fn reparsed(&self, content_xml: Arc<str>) -> CoreResult<Self> {
        self.check_source_core()?;
        let parsed = (|| {
            validate_content_part(&content_xml, BODY_MARKER, FAMILY_NAME)?;
            let open_parse = crate::open_parse::OpenParse::run(&content_xml, self.xml_limits)?;
            let (settings, outputs) = open_parse.finish()?;
            let crate::open_parse::OpenOutputs {
                location: _location,
                definitions,
                sheets,
                columns,
                tolerance: content_tolerance,
            } = outputs;
            Ok((definitions, sheets, columns, settings, content_tolerance))
        })();
        let (definitions, sheets, columns, settings, content_tolerance) =
            prefer_current(self.source.as_ref(), self.source_version, parsed)?;
        let mut tolerance = self.package.tolerance_report().clone();
        tolerance.append(&content_tolerance);
        Ok(Self {
            content_xml,
            definitions,
            sheets: Arc::from(sheets),
            columns,
            settings,
            tolerance,
            replaced: true,
            deferred: None,
            ..self.share()
        })
    }

    /// Write this spreadsheet as a complete ODS package: the source archive
    /// with only `content.xml` replaced by the committed content (an
    /// unedited spreadsheet writes its source).
    ///
    /// Every other member is copied raw from the retained source, so memory
    /// stays bounded by `content.xml`. A source that changed since open is
    /// refused before any byte is written.
    ///
    /// # Errors
    ///
    /// Returns the typed publication failure with the sink progress it
    /// observed.
    pub fn write_to<W: Write>(
        &self,
        writer: W,
    ) -> Result<SourceContentPublicationReport, SourceContentPublicationError> {
        self.write_to_with_options(writer, SourceContentPublicationOptions::default())
    }

    /// [`Self::write_to`] under explicit replacement and output ceilings,
    /// cancellation, payload verification and execution policy.
    ///
    /// # Errors
    ///
    /// As [`Self::write_to`].
    pub fn write_to_with_options<W: Write>(
        &self,
        writer: W,
        options: SourceContentPublicationOptions,
    ) -> Result<SourceContentPublicationReport, SourceContentPublicationError> {
        if let Err(error) = self.check_source_core() {
            return Err(match error {
                CoreError::SourceChanged { expected, observed } => {
                    SourceContentPublicationError::SourceChanged {
                        expected,
                        observed,
                        progress:
                            litchi_odf_common::core::SourceContentPublicationProgress::Untouched,
                    }
                },
                other => SourceContentPublicationError::Core(other),
            });
        }
        self.package.write_content_xml_to_stream_with_options(
            writer,
            self.written_content_xml().as_bytes(),
            options,
        )
    }

    /// Atomically replace `path` with this spreadsheet (full durability).
    ///
    /// # Errors
    ///
    /// Returns the publication or I/O failure; the destination is unchanged
    /// unless the error is a committed-I/O payload.
    #[cfg(any(unix, windows))]
    pub fn save(&self, path: impl AsRef<Path>) -> Result<(), OdfError> {
        self.save_with_durability(path, litchi_core::Durability::Full)
    }

    /// Atomically replace `path` with this spreadsheet under explicit
    /// durability.
    ///
    /// # Errors
    ///
    /// As [`Self::save`].
    #[cfg(any(unix, windows))]
    pub fn save_with_durability(
        &self,
        path: impl AsRef<Path>,
        durability: litchi_core::Durability,
    ) -> Result<(), OdfError> {
        litchi_core::atomic::save(
            path.as_ref(),
            durability,
            litchi_core::atomic::Overwrite::Replace,
            |writer| self.write_to(writer).map(drop).map_err(OdfError::from),
            || self.check_source_core().map_err(OdfError::from),
        )
    }

    /// Return the cached row-edit layout of the retained `content.xml`.
    ///
    /// The layout is a pure function of the immutable `content_xml`
    /// projection, so it is scanned at most once per owner. Only successful
    /// scans are cached; a failed scan re-runs on the next commit and returns
    /// the same error. The first commit on an owner populates the cache as a
    /// side effect of its normal scan, so single-transaction lifecycles pay
    /// exactly one scan, unchanged.
    pub(crate) fn cached_content_layout(
        &self,
    ) -> Option<&crate::worksheet::package::ContentLayout> {
        self.content_layout.get()
    }

    /// Cache a layout scanned from this owner's `content.xml`.
    ///
    /// A concurrent first commit may scan twice; one result is published and
    /// the other is dropped, and both are pure functions of the same input.
    pub(crate) fn cache_content_layout(&self, layout: crate::worksheet::package::ContentLayout) {
        let _unused = self.content_layout.set(layout);
    }

    /// Return the cached protection facts used by source-backed cell edits.
    ///
    /// The facts are a pure function of the retained, immutable `content.xml`
    /// and `styles.xml` projections, so they are computed at most once per
    /// owner. Parse failures are not cached: every failed call re-runs the
    /// same validation and returns the same error.
    pub(crate) fn edit_protection(&self) -> CoreResult<&(bool, Vec<String>)> {
        if self.deferred.is_some() {
            return self.effective()?.edit_protection();
        }
        if let Some(protection) = self.edit_protection.get() {
            return Ok(protection);
        }
        let computed = crate::protection::source_edit_protection(
            &self.content_xml,
            self.styles_xml.as_deref(),
            &self.xml_limits,
        )?;
        Ok(self.edit_protection.get_or_init(|| computed))
    }

    /// Check the source identity and revision without reading a member.
    pub fn check_source(&self) -> FamilyResult<()> {
        Ok(self.check_source_core()?)
    }

    fn check_source_core(&self) -> CoreResult<()> {
        ensure_current(self.source_version, self.source.version()?)
    }

    /// Everything a tolerant read repaired while this spreadsheet was opened.
    ///
    /// An empty report means the document conformed; see
    /// [`litchi_odf_common::leniency::ToleranceReport`].
    #[inline]
    #[must_use]
    pub fn tolerance_report(&self) -> &litchi_odf_common::leniency::ToleranceReport {
        match self.effective() {
            Ok(projection) => &projection.tolerance,
            Err(_) => &self.tolerance,
        }
    }

    /// Return the source identity captured during open.
    #[must_use = "the captured source version identifies this source snapshot"]
    pub fn source_version(&self) -> FamilyResult<SourceVersion> {
        self.check_source_core()?;
        let value = self.source_version;
        self.check_source_core()?;
        Ok(value)
    }

    /// Return the captured source length.
    pub fn source_len(&self) -> FamilyResult<u64> {
        self.check_source_core()?;
        let value = self.package.len();
        self.check_source_core()?;
        Ok(value)
    }

    /// Borrow the validated `content.xml` snapshot.
    pub fn content_xml(&self) -> FamilyResult<&str> {
        self.check_source_core()?;
        let value = self.written_content_xml().as_ref();
        self.check_source_core()?;
        Ok(value)
    }

    pub(crate) fn content_xml_arc(&self) -> CoreResult<Arc<str>> {
        self.check_source_core()?;
        let value = Arc::clone(self.written_content_xml());
        self.check_source_core()?;
        Ok(value)
    }

    pub(crate) fn sheet_metadata_signed(&self) -> CoreResult<bool> {
        self.check_source_core()?;
        let signed = self
            .package
            .files()?
            .into_iter()
            .any(|path| litchi_odf_common::core::package::is_signature_owner_path(&path));
        self.check_source_core()?;
        Ok(signed)
    }

    /// Default style of a logical column, using zero-based sheet and column positions.
    ///
    /// # Errors
    /// Returns an error for an invalid column run or a changed source.
    pub fn column_default(&self, sheet: usize, column: usize) -> FamilyResult<Option<&str>> {
        let owner = self.effective()?;
        owner.check_source_core()?;
        Ok(owner.columns.get(sheet, column)?)
    }

    /// Sheet, row and column attributes indexed with the worksheet runs.
    ///
    /// # Errors
    /// Returns an error if the backing source is stale or unavailable.
    pub fn layout_index(&self) -> FamilyResult<&crate::worksheet::LayoutIndex> {
        let owner = self.effective()?;
        owner.check_source_core()?;
        Ok(&owner.columns.layout)
    }

    /// Borrow the optional validated `styles.xml` snapshot.
    pub fn styles_xml(&self) -> FamilyResult<Option<&str>> {
        self.check_source_core()?;
        let value = self.styles_xml.as_deref();
        self.check_source_core()?;
        Ok(value)
    }

    /// Capture the source-bound standalone table-template catalog.
    pub fn table_templates(&self) -> FamilyResult<crate::styles::table_template::Snapshot> {
        self.check_source_core()?;
        let result =
            crate::styles::table_template::Snapshot::from_source(self.styles_xml.as_deref());
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// Capture source-bound, inert scenario declarations without applying
    /// values, evaluating formulas, or refreshing external data.
    pub fn scenarios(&self) -> FamilyResult<crate::scenario::Snapshot> {
        if self.deferred.is_some() {
            return self.effective()?.scenarios();
        }
        self.check_source_core()?;
        let result = crate::scenario::Snapshot::parse(&self.content_xml);
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result.map_err(|error| {
                CoreError::InvalidFormat(format!(
                    "ODS scenario metadata inspection failed: {error}"
                ))
            }),
        )?)
    }

    /// Return compact cross-format metadata projected from `meta.xml`.
    pub fn metadata(&self) -> FamilyResult<&Metadata> {
        self.check_source_core()?;
        let value = self.metadata.value();
        self.check_source_core()?;
        Ok(value)
    }

    /// Return the complete typed ODF metadata projection.
    pub fn odf_metadata(&self) -> FamilyResult<&crate::metadata::Metadata> {
        self.check_source_core()?;
        let value = self.metadata.odf();
        self.check_source_core()?;
        Ok(value)
    }

    /// Return the retained metadata snapshot, including optional source XML.
    pub fn metadata_snapshot(&self) -> FamilyResult<&crate::metadata::Snapshot> {
        self.check_source_core()?;
        let value = &self.metadata;
        self.check_source_core()?;
        Ok(value)
    }

    /// Return spreadsheet calculation settings, if declared.
    pub fn settings(&self) -> FamilyResult<Option<&Settings>> {
        if self.deferred.is_some() {
            return self.effective()?.settings();
        }
        self.check_source_core()?;
        let value = self.settings.as_ref();
        self.check_source_core()?;
        Ok(value)
    }

    /// Alias for [`Self::settings`].
    pub fn calculation_settings(&self) -> FamilyResult<Option<&Settings>> {
        self.settings()
    }

    /// Return named definitions in document order.
    pub fn definitions(&self) -> FamilyResult<&[Definition]> {
        if self.deferred.is_some() {
            return self.effective()?.definitions();
        }
        self.check_source_core()?;
        let value = self.definitions.as_slice();
        self.check_source_core()?;
        Ok(value)
    }

    /// Return typed worksheets in document order.
    pub fn sheets(&self) -> FamilyResult<&[Sheet]> {
        if self.deferred.is_some() {
            return self.effective()?.sheets();
        }
        self.check_source_core()?;
        let value = self.sheets.as_ref();
        self.check_source_core()?;
        Ok(value)
    }

    /// Return the number of worksheets.
    pub fn sheet_count(&self) -> FamilyResult<usize> {
        if self.deferred.is_some() {
            return self.effective()?.sheet_count();
        }
        self.check_source_core()?;
        let value = self.sheets.len();
        self.check_source_core()?;
        Ok(value)
    }

    /// Return worksheet names in document order.
    pub fn sheet_names(&self) -> FamilyResult<Vec<String>> {
        if self.deferred.is_some() {
            return self.effective()?.sheet_names();
        }
        self.check_source_core()?;
        let result = (|| {
            let mut names = Vec::new();
            names
                .try_reserve_exact(self.sheets.len())
                .map_err(|source| CoreError::Allocation {
                    resource: "ODS source worksheet names",
                    source,
                })?;
            names.extend(self.sheets.iter().map(|sheet| sheet.name.clone()));
            Ok(names)
        })();
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// Select one worksheet by exact ODF name.
    pub fn sheet(&self, name: &str) -> FamilyResult<Option<&Sheet>> {
        if self.deferred.is_some() {
            return self.effective()?.sheet(name);
        }
        self.check_source_core()?;
        let value = self.sheets.iter().find(|sheet| sheet.name == name);
        self.check_source_core()?;
        Ok(value)
    }

    /// Select one worksheet by checked zero-based position.
    pub fn sheet_at(&self, index: usize) -> FamilyResult<Option<&Sheet>> {
        if self.deferred.is_some() {
            return self.effective()?.sheet_at(index);
        }
        self.check_source_core()?;
        let value = self.sheets.get(index);
        self.check_source_core()?;
        Ok(value)
    }

    /// Select one physical cell run by worksheet name and logical position.
    pub fn cell(
        &self,
        sheet_name: &str,
        row: usize,
        column: usize,
    ) -> FamilyResult<Option<CellView<'_>>> {
        if self.deferred.is_some() {
            return self.effective()?.cell(sheet_name, row, column);
        }
        self.check_source_core()?;
        let value = self.cell_unchecked(CellSelector::new(sheet_name, row, column));
        self.check_source_core()?;
        Ok(value)
    }

    fn cell_unchecked(&self, selector: CellSelector<'_>) -> Option<CellView<'_>> {
        let sheet_index = self
            .sheets
            .iter()
            .position(|sheet| sheet.name == selector.sheet_name)?;
        let direct = || self.sheets[sheet_index].cell_view(selector.row, selector.column);

        if let Some(locator) = self.cell_locator.get() {
            return Some(locator.as_ref().map_or_else(direct, |locator| {
                locator.cell_view(&self.sheets, sheet_index, selector.row, selector.column)
            }));
        }

        let previous = self
            .cell_queries
            .fetch_update(Ordering::Relaxed, Ordering::Relaxed, |count| {
                Some(count.saturating_add(1))
            })
            .unwrap_or(usize::MAX);
        if previous.saturating_add(1) >= super::cell_locator::BUILD_QUERY_THRESHOLD {
            let locator = self
                .cell_locator
                .get_or_init(|| super::cell_locator::CellLocator::try_build(&self.sheets));
            return Some(locator.as_ref().map_or_else(direct, |locator| {
                locator.cell_view(&self.sheets, sheet_index, selector.row, selector.column)
            }));
        }

        Some(direct())
    }

    /// Look up an ordered batch of logical cells with one source freshness
    /// check before and one after the complete operation.
    ///
    /// A missing worksheet produces `None` for that selector, while an
    /// existing worksheet with no physical cell at the coordinate produces
    /// `Some(CellView::Missing)`, exactly matching [`Self::cell`].  Results
    /// retain selector order and duplicate selectors are allowed.  The
    /// lookup and any adaptive index construction perform no source I/O.
    ///
    /// # Errors
    ///
    /// Returns [`CoreError::SourceChanged`] if the source is stale before or during
    /// the batch, a typed allocation error when the result vector cannot be
    /// reserved, or an invalid-format error when the selector bound is
    /// exceeded.  A stale source takes precedence over an operation error
    /// observed while finalizing the batch.
    pub fn cell_batch(
        &self,
        selectors: &[CellSelector<'_>],
    ) -> FamilyResult<Vec<Option<CellView<'_>>>> {
        if self.deferred.is_some() {
            return self.effective()?.cell_batch(selectors);
        }
        self.check_source_core()?;
        let result = self.cell_batch_unchecked(selectors);
        let final_check = self.check_source_core();
        match final_check {
            Err(error) => Err(error.into()),
            Ok(()) => Ok(result?),
        }
    }

    fn cell_batch_unchecked(
        &self,
        selectors: &[CellSelector<'_>],
    ) -> CoreResult<Vec<Option<CellView<'_>>>> {
        super::validate_cell_batch_len(selectors.len())?;
        let mut values = Vec::new();
        values
            .try_reserve_exact(selectors.len())
            .map_err(|source| CoreError::Allocation {
                resource: "ODS source cell lookup batch results",
                source,
            })?;
        for &selector in selectors {
            values.push(self.cell_unchecked(selector));
        }
        Ok(values)
    }

    /// Alias for [`Self::cell_batch`].
    pub fn cells(&self, selectors: &[CellSelector<'_>]) -> FamilyResult<Vec<Option<CellView<'_>>>> {
        self.cell_batch(selectors)
    }

    /// Extract displayed worksheet text using tab-separated cells and
    /// newline-separated rows, preserving sheet order.
    pub fn text(&self) -> FamilyResult<String> {
        if self.deferred.is_some() {
            return self.effective()?.text();
        }
        self.check_source_core()?;
        let result = project_text(&self.sheets);
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// Write displayed worksheet text to a caller-owned sequential sink.
    ///
    /// Each logical worksheet row is a paragraph-like semantic object. Cells
    /// within a row are separated by tabs, repeated cells and rows are
    /// expanded in document order, and an empty worksheet is represented by
    /// an empty object so the default output retains the existing `text()`
    /// newline projection. The shared output policy controls separators,
    /// empty-object handling, and caller-selected resource limits.
    ///
    /// The conversion does not construct the document-wide `String` returned
    /// by [`Self::text`]. The existing 64 MiB ODS projected-text safety ceiling
    /// is charged incrementally before each row object is emitted. Output may
    /// be partial when a document limit, output limit, or sink failure is
    /// observed. This method never flushes or rolls back the caller-owned sink
    /// and has no cancellation hook. A source revision observed before or
    /// after conversion takes precedence over another failure while
    /// preserving the sink progress accumulated so far.
    pub fn write_text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> Result<TextOutputReport, TextOutputError<CoreError>> {
        if self.deferred.is_some() {
            match self.effective() {
                Ok(projection) => return projection.write_text_to(output, options),
                Err(error) => {
                    let writer = SequentialTextWriter::new(output, options);
                    return Err(writer.document_error(error));
                },
            }
        }
        let mut writer = SequentialTextWriter::new(output, options);
        let conversion = match self.check_source_core() {
            Ok(()) => write_text_to_sheets(&self.sheets, &mut writer, options),
            Err(error) => Err(writer.document_error(error)),
        };

        match self.check_source_core() {
            Err(error) => Err(writer.document_error(error)),
            Ok(()) => conversion.map(|()| writer.finish()),
        }
    }

    /// List package members without reading their payloads.
    pub fn files(&self) -> FamilyResult<Vec<String>> {
        self.check_source_core()?;
        let result = self.package.files();
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// List package media members without reading their payloads.
    pub fn media_files(&self) -> FamilyResult<Vec<String>> {
        self.check_source_core()?;
        let result = self.package.media_files();
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// Read one safe, package-contained member on demand.
    pub fn member_data(&self, path: &str) -> FamilyResult<Option<Vec<u8>>> {
        self.check_source_core()?;
        let result = (|| {
            let path = resolve_package_path(path)?;
            if !self.package.has_file(&path)? {
                return Ok(None);
            }
            if !self.is_pristine() && path == "content.xml" {
                return copy_member(self.written_content_xml().as_bytes()).map(Some);
            }
            self.package.get_file(&path).map(Some)
        })();
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// Read one safe package media member on demand.
    pub fn media_data(&self, path: &str) -> FamilyResult<Option<Vec<u8>>> {
        self.check_source_core()?;
        let result = (|| {
            let path = resolve_package_path(path)?;
            if !is_media_path(&path) {
                return Ok(None);
            }
            self.member_data(&path).map_err(CoreError::from)
        })();
        Ok(prefer_current(
            self.source.as_ref(),
            self.source_version,
            result,
        )?)
    }

    /// Read one package media member selected by the established ODF image
    /// inventory without following links or fragments.
    pub fn image_data(
        &self,
        image: &litchi_odf_common::media::Image,
    ) -> FamilyResult<Option<Vec<u8>>> {
        let Some(path) = image.package_path() else {
            self.check_source_core()?;
            return Ok(None);
        };
        // `Image::package_path` is already a manifest-aware, safe package
        // part selected by the ODF media scanner.  Do not apply the
        // Pictures/uppercase-sensitive media inventory heuristic here.
        self.member_data(path)
    }

    /// Explicitly materialize this source into an immutable
    /// [`crate::Package`]. The source-backed owner stays usable, so a
    /// caller that retains it for reads can build the editable owner on
    /// demand.
    ///
    /// # Errors
    ///
    /// Returns a source-changed, archive or family-validation failure.
    pub fn materialize(&self) -> FamilyResult<crate::Package> {
        self.check_source_core()?;
        let source = Arc::clone(&self.source);
        let source_version = self.source_version;
        if !self.is_pristine() {
            // A committed spreadsheet materializes the package it writes.
            let mut bytes = Vec::new();
            self.write_to(&mut bytes).map_err(|error| match error {
                SourceContentPublicationError::Core(error) => error,
                other => CoreError::from(OdfError::from(other)),
            })?;
            let result = crate::Package::from_bytes_with_options(
                &bytes,
                OpenOptions::new().xml_limits(self.xml_limits),
            )
            .map_err(CoreError::from);
            return Ok(prefer_current(source.as_ref(), source_version, result)?);
        }
        let package = prefer_current(source.as_ref(), source_version, self.package.materialize())?;
        let result = crate::Package::from_materialized(
            package,
            OpenOptions::new().xml_limits(self.xml_limits),
        );
        Ok(prefer_current(source.as_ref(), source_version, result)?)
    }
}

fn copy_member(bytes: &[u8]) -> CoreResult<Vec<u8>> {
    let mut copy = Vec::new();
    copy.try_reserve_exact(bytes.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODS committed content.xml copy",
            source,
        })?;
    copy.extend_from_slice(bytes);
    Ok(copy)
}

#[cfg(any(unix, windows))]
fn file_source(path: impl AsRef<Path>) -> CoreResult<Arc<dyn ReadAt>> {
    Ok(Arc::new(FileSource::open(path)?))
}

fn ensure_current(expected: SourceVersion, observed: SourceVersion) -> CoreResult<()> {
    if expected == observed {
        Ok(())
    } else {
        Err(CoreError::SourceChanged { expected, observed })
    }
}

fn prefer_current<T>(
    source: &dyn ReadAt,
    expected: SourceVersion,
    result: CoreResult<T>,
) -> CoreResult<T> {
    let observed = source.version()?;
    ensure_current(expected, observed)?;
    result
}

pub(crate) fn project_text(sheets: &[Sheet]) -> CoreResult<String> {
    let capacity = text_capacity(sheets)?;
    let mut output = String::new();
    output
        .try_reserve_exact(capacity)
        .map_err(|source| CoreError::Allocation {
            resource: "ODS source text projection",
            source,
        })?;
    for (sheet_index, sheet) in sheets.iter().enumerate() {
        if sheet_index != 0 {
            output.push('\n');
        }
        for (row_index, row) in sheet.rows.iter().enumerate() {
            if row_index != 0 {
                output.push('\n');
            }
            for logical_row in 0..row.repeat() {
                if logical_row != 0 {
                    output.push('\n');
                }
                let mut first = true;
                for cell in &row.cells {
                    for _ in 0..cell.repeat() {
                        if !first {
                            output.push('\t');
                        }
                        first = false;
                        output.push_str(cell.visible_text());
                    }
                }
            }
        }
    }
    Ok(output)
}

/// Stream the established ODS text projection through the shared bounded
/// writer without constructing one document-wide output string.
pub(crate) fn write_text_to_sheets<'options, 'output, W: Write + ?Sized>(
    sheets: &[Sheet],
    writer: &mut SequentialTextWriter<'options, 'output, W>,
    options: TextOutputOptions<'options>,
) -> Result<(), TextOutputError<CoreError>> {
    let mut budget = SinkTextBudget {
        bytes: 0,
        logical_rows: 0,
        sheet: String::new(),
    };

    for sheet in sheets {
        budget.sheet.clone_from(&sheet.name);
        if sheet.rows.is_empty() {
            charge_sink_object(
                &mut budget,
                writer,
                options,
                0,
                options.include_empty_objects(),
            )?;
            writer.write_object(TextObjectKind::Paragraph, "")?;
            continue;
        }
        for row in &sheet.rows {
            let value_bytes = row_text_bytes(row).map_err(|error| writer.document_error(error))?;
            if value_bytes == 0 && !options.include_empty_objects() {
                budget
                    .charge_logical_rows(row.repeat())
                    .map_err(|error| writer.document_error(error))?;
                continue;
            }
            let mut remaining = row.repeat();
            while remaining != 0 {
                budget
                    .charge_logical_rows(1)
                    .map_err(|error| writer.document_error(error))?;
                let included = value_bytes != 0 || options.include_empty_objects();
                charge_sink_object(&mut budget, writer, options, value_bytes, included)?;
                writer.write_joined_object(
                    TextObjectKind::Paragraph,
                    || RowTextFragments::new(row),
                    "\t",
                )?;
                remaining -= 1;
            }
        }
    }
    Ok(())
}

/// Incremental format-owned output accounting for the established ODS text
/// projection. The existing text limit is retained, but no document-wide
/// output buffer is reserved or built on the sink path.
struct SinkTextBudget {
    bytes: usize,
    logical_rows: usize,
    /// The worksheet being charged, which a limit error names.
    sheet: String,
}

impl SinkTextBudget {
    fn charge(&mut self, additional: usize) -> CoreResult<()> {
        self.bytes = self
            .bytes
            .checked_add(additional)
            .ok_or_else(|| CoreError::InvalidFormat("ODS source text size overflow".to_string()))?;
        if self.bytes > crate::worksheet::validation::MAX_TEXT_BYTES {
            return Err(text_projection_limit(&self.sheet, self.bytes));
        }
        Ok(())
    }

    fn charge_logical_rows(&mut self, additional: usize) -> CoreResult<()> {
        self.logical_rows = self.logical_rows.checked_add(additional).ok_or_else(|| {
            CoreError::InvalidFormat("ODS logical row count overflows address space".to_string())
        })?;
        if self.logical_rows > MAX_STREAM_LOGICAL_ROWS {
            return Err(CoreError::InvalidFormat(format!(
                "ODS semantic text traversal exceeds the {MAX_STREAM_LOGICAL_ROWS} logical-row safety limit"
            )));
        }
        Ok(())
    }
}

/// Aggregate logical-row work bound for the sink traversal. It intentionally
/// matches the existing per-sheet ODS logical-row ceiling so repeated runs
/// cannot multiply traversal work across the permitted sheet count.
const MAX_STREAM_LOGICAL_ROWS: usize = crate::worksheet::validation::MAX_LOGICAL_ROWS;

fn charge_sink_object<'options, 'output, W: Write + ?Sized>(
    budget: &mut SinkTextBudget,
    writer: &SequentialTextWriter<'options, 'output, W>,
    options: TextOutputOptions<'options>,
    value_bytes: usize,
    included: bool,
) -> Result<(), TextOutputError<CoreError>> {
    if !included {
        return Ok(());
    }
    let separator_bytes = if writer.progress().objects_written() == 0 {
        0
    } else {
        options.paragraph_separator().len()
    };
    let required = separator_bytes
        .checked_add(value_bytes)
        .ok_or_else(|| CoreError::InvalidFormat("ODS source text size overflow".to_string()))
        .map_err(|error| writer.document_error(error))?;
    budget
        .charge(required)
        .map_err(|error| writer.document_error(error))
}

fn row_text_bytes(row: &crate::worksheet::Row) -> CoreResult<usize> {
    let mut fragments = 0usize;
    let mut bytes = 0usize;
    for cell in &row.cells {
        let repeat = cell.repeat();
        if fragments != 0 {
            bytes = bytes.checked_add(1).ok_or_else(|| {
                CoreError::InvalidFormat("ODS source text size overflow".to_string())
            })?;
        }
        bytes = bytes
            .checked_add(
                cell.visible_text()
                    .len()
                    .checked_mul(repeat)
                    .ok_or_else(|| {
                        CoreError::InvalidFormat("ODS source text size overflow".to_string())
                    })?,
            )
            .ok_or_else(|| CoreError::InvalidFormat("ODS source text size overflow".to_string()))?;
        bytes = bytes
            .checked_add(repeat.checked_sub(1).ok_or_else(|| {
                CoreError::InvalidFormat("ODS cell repetition must be positive".to_string())
            })?)
            .ok_or_else(|| CoreError::InvalidFormat("ODS source text size overflow".to_string()))?;
        fragments = fragments
            .checked_add(repeat)
            .ok_or_else(|| CoreError::InvalidFormat("ODS source text size overflow".to_string()))?;
    }
    Ok(bytes)
}

/// Replay a physical row's cell text without expanding repeated cells into a
/// temporary vector. The iterator is recreated for the writer's bounded
/// preflight and emission passes.
struct RowTextFragments<'a> {
    cells: std::slice::Iter<'a, crate::worksheet::Cell>,
    current: Option<(&'a str, usize)>,
}

impl<'a> RowTextFragments<'a> {
    fn new(row: &'a crate::worksheet::Row) -> Self {
        Self {
            cells: row.cells.iter(),
            current: None,
        }
    }
}

impl<'a> Iterator for RowTextFragments<'a> {
    type Item = &'a str;

    fn next(&mut self) -> Option<Self::Item> {
        if let Some((text, remaining)) = self.current.take() {
            if remaining > 1 {
                self.current = Some((text, remaining - 1));
            }
            return Some(text);
        }

        let cell = self.cells.next()?;
        let text = cell.visible_text();
        let repeat = cell.repeat();
        if repeat > 1 {
            self.current = Some((text, repeat - 1));
        }
        Some(text)
    }
}

/// The typed limit for worksheet text that would take `observed` bytes once
/// worksheet `sheet` is reached, more than the projection's safety ceiling.
fn text_projection_limit(sheet: &str, observed: usize) -> CoreError {
    CoreError::ResourceLimit(litchi_core::ResourceLimit {
        resource: litchi_core::Resource::OutputBytes,
        observed: u64::try_from(observed).unwrap_or(u64::MAX),
        limit: u64::try_from(crate::worksheet::validation::MAX_TEXT_BYTES).unwrap_or(u64::MAX),
        scope: Arc::from(format!("text of ODS worksheet \"{sheet}\"")),
    })
}

fn text_capacity(sheets: &[Sheet]) -> CoreResult<usize> {
    let mut total = 0usize;
    for (sheet_index, sheet) in sheets.iter().enumerate() {
        if sheet_index != 0 {
            total = total.checked_add(1).ok_or_else(|| {
                CoreError::InvalidFormat("ODS source text size overflow".to_string())
            })?;
            if total > crate::worksheet::validation::MAX_TEXT_BYTES {
                return Err(text_projection_limit(&sheet.name, total));
            }
        }
        for (row_index, row) in sheet.rows.iter().enumerate() {
            if row_index != 0 {
                total = total.checked_add(1).ok_or_else(|| {
                    CoreError::InvalidFormat("ODS source text size overflow".to_string())
                })?;
            }
            let row_repeat = row.repeat();
            let mut row_size = 0usize;
            let mut cells = 0usize;
            for cell in &row.cells {
                let repeat = cell.repeat();
                let payload = cell
                    .visible_text()
                    .len()
                    .checked_mul(repeat)
                    .ok_or_else(|| {
                        CoreError::InvalidFormat("ODS source text size overflow".to_string())
                    })?;
                row_size = row_size.checked_add(payload).ok_or_else(|| {
                    CoreError::InvalidFormat("ODS source text size overflow".to_string())
                })?;
                cells = cells.checked_add(repeat).ok_or_else(|| {
                    CoreError::InvalidFormat("ODS source text size overflow".to_string())
                })?;
            }
            row_size = row_size
                .checked_add(cells.saturating_sub(1))
                .ok_or_else(|| {
                    CoreError::InvalidFormat("ODS source text size overflow".to_string())
                })?;
            let repeated_row_separators = row_repeat.checked_sub(1).ok_or_else(|| {
                CoreError::InvalidFormat("ODS row repetition must be positive".to_string())
            })?;
            total = total
                .checked_add(row_size.checked_mul(row_repeat).ok_or_else(|| {
                    CoreError::InvalidFormat("ODS source text size overflow".to_string())
                })?)
                .ok_or_else(|| {
                    CoreError::InvalidFormat("ODS source text size overflow".to_string())
                })?;
            total = total.checked_add(repeated_row_separators).ok_or_else(|| {
                CoreError::InvalidFormat("ODS source text size overflow".to_string())
            })?;
            if total > crate::worksheet::validation::MAX_TEXT_BYTES {
                return Err(text_projection_limit(&sheet.name, total));
            }
        }
    }
    Ok(total)
}

/// Check the caller's semantic part-size limits against the declared member
/// sizes before any part is inflated.
fn check_semantic_part_sizes(
    package: &SourceBackedPackage,
    limits: litchi_odf_common::SemanticLimits,
) -> Result<(), OdfError> {
    if limits.is_default() {
        return Ok(());
    }
    if let Some(size) = package.member_materialized_size("content.xml")? {
        limits.check(litchi_odf_common::SemanticLimitKind::ContentBytes, size)?;
    }
    if let Some(size) = package.member_materialized_size("styles.xml")? {
        limits.check(litchi_odf_common::SemanticLimitKind::StylesBytes, size)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{SourceBackedSpreadsheet, project_text};
    use crate::worksheet::{Cell, CellValue, Row, Sheet};
    use crate::{CellSelector, MAX_CELL_SELECTORS};
    use litchi_core::{Error as CoreError, OwnedSource, ReadAt, SourceVersion, TextOutputOptions};
    use litchi_odf_common::Error as OdfError;
    use std::io::{Cursor, Read, Write};
    use std::ptr;
    use std::sync::{
        Arc,
        atomic::{AtomicU64, AtomicUsize, Ordering},
    };
    use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

    const MIME: &str = "application/vnd.oasis.opendocument.spreadsheet";
    const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    const TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";

    fn package() -> Vec<u8> {
        let content = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-row table:number-rows-repeated="2"><table:table-cell office:value-type="string"><text:p>hello</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>world</text:p></table:table-cell></table:table-row></table:table><table:table table:name="Sheet2"/></office:spreadsheet></office:body></office:document-content>"#
        );
        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer.set_mimetype(MIME).expect("ODS MIME");
        writer
            .add_file("content.xml", content.as_bytes())
            .expect("ODS content");
        writer
            .add_file_with_media_type("Pictures/sample.bin", b"media", "application/octet-stream")
            .expect("ODS media");
        writer.finish_to_bytes().expect("ODS package")
    }

    fn non_repeated_package() -> Vec<u8> {
        let content = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="string"><text:p>hello</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>world</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
        );
        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer.set_mimetype(MIME).expect("ODS MIME");
        writer
            .add_file("content.xml", content.as_bytes())
            .expect("ODS content");
        writer.finish_to_bytes().expect("ODS package")
    }

    #[test]
    fn source_projection_matches_owned_semantics_and_materializes_explicitly() {
        let bytes = package();
        let source =
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(bytes.clone())))
                .expect("source ODS");
        assert_eq!(source.sheet_names().unwrap(), ["Sheet1", "Sheet2"]);
        assert_eq!(source.sheet_count().unwrap(), 2);
        assert!(matches!(
            source.cell("Sheet1", 0, 0).unwrap(),
            Some(crate::worksheet::CellView::Stored(cell)) if cell.text == "hello"
        ));
        assert_eq!(source.text().unwrap(), "hello\tworld\nhello\tworld\n");
        assert_eq!(source.media_files().unwrap(), ["Pictures/sample.bin"]);
        assert_eq!(
            source.media_data("Pictures/sample.bin").unwrap(),
            Some(b"media".to_vec())
        );
        assert!(
            source
                .media_data("../outside.bin")
                .unwrap_err()
                .to_string()
                .contains("package href escapes the package root")
        );

        let owned = crate::Workbook::from_bytes(bytes).expect("owned ODS");
        assert_eq!(owned.sheets().len(), source.sheet_count().unwrap());
        let materialized = source.materialize().expect("materialize ODS");
        assert_eq!(materialized.workbook().unwrap().sheets(), owned.sheets());
    }

    #[test]
    fn source_text_sink_does_not_populate_cell_locator() {
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(package())))
                .expect("source ODS");
        assert!(spreadsheet.cell_locator.get().is_none());

        let mut output = Vec::new();
        spreadsheet
            .write_text_to(&mut output, TextOutputOptions::default())
            .expect("source text sink");

        assert!(spreadsheet.cell_locator.get().is_none());
    }

    #[test]
    fn repeated_row_projection_counts_emitted_separators_in_the_bound() {
        let mut sheet = Sheet::new("Sheet1").expect("sheet");
        let mut row = Row::repeated(crate::worksheet::validation::MAX_TEXT_BYTES / 2 + 1)
            .expect("repeated row");
        row.push_cell(Cell::new(CellValue::Text("x".to_owned()), "x"))
            .expect("cell");
        sheet.rows.push(row);
        assert!(matches!(
            project_text(&[sheet]),
            Err(litchi_core::Error::ResourceLimit(limit))
                if limit.resource == litchi_core::Resource::OutputBytes
                    && limit.scope.contains("\"Sheet1\"")
        ));
    }

    #[test]
    fn content_validation_eof_error_beats_styles_member_load() {
        // The fused open parse completes content validation (pass 1) before
        // the styles.xml member loads, exactly as the standalone check did:
        // an unclosed content.xml root must beat a non-UTF-8 styles.xml.
        let content = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet/>"#
        );
        let mut archive = ZipArchive::new(Cursor::new(package())).expect("ZIP archive");
        let mut output = Cursor::new(Vec::new());
        {
            let mut writer = ZipWriter::new(&mut output);
            let options =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
            for index in 0..archive.len() {
                let (name, mut data) = {
                    let mut entry = archive.by_index(index).expect("ZIP entry");
                    let name = entry.name().expect("valid ZIP member name").into_owned();
                    let mut data = Vec::new();
                    entry.read_to_end(&mut data).expect("ZIP entry bytes");
                    (name, data)
                };
                if name == "content.xml" {
                    data = content.clone().into_bytes();
                } else if name == "META-INF/manifest.xml" {
                    let manifest = String::from_utf8(data).expect("manifest UTF-8");
                    data = manifest
                        .replace(
                            "</manifest:manifest>",
                            r#"<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>"#,
                        )
                        .into_bytes();
                }
                writer.start_file(name, options).expect("ZIP entry");
                writer.write_all(&data).expect("ZIP entry write");
            }
            writer.start_file("styles.xml", options).expect("ZIP entry");
            writer.write_all(&[0xff, 0xfe]).expect("ZIP entry write");
            writer.finish().expect("ZIP finish");
        }
        let error =
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(output.into_inner())))
                .expect_err("unclosed content.xml must fail");
        assert_eq!(
            error.to_string(),
            "Invalid format: ODS content.xml ended before its root element was closed"
        );
    }

    #[test]
    fn source_checks_revision_and_is_send_sync() {
        fn assert_send_sync<T: Send + Sync>() {}
        assert_send_sync::<SourceBackedSpreadsheet>();

        let bytes = package();
        let source = Arc::new(MutableSource::new(bytes));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        source.bump();
        assert!(matches!(
            spreadsheet.sheet_count(),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));
        assert!(matches!(
            spreadsheet.text(),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));
        assert!(matches!(
            spreadsheet.member_data("Pictures/sample.bin"),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));
        assert!(matches!(
            spreadsheet.materialize(),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));
    }

    #[test]
    fn source_edit_protection_is_lazy_and_shared_across_sequential_edits() {
        let source = Arc::new(CountingSource::new(non_repeated_package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let after_open = source.reads();

        assert!(spreadsheet.edit_protection.get().is_none());
        let mut first = spreadsheet.edit_cells().expect("first edit");
        assert!(spreadsheet.edit_protection.get().is_none());
        assert_eq!(source.reads(), after_open);

        // A mutation initializes protection only when the first mutation
        // needs it; construction itself remains read-free.
        assert_eq!(
            first
                .set_cell(
                    "Sheet1",
                    0,
                    0,
                    Cell::new(CellValue::Text("changed".to_string()), "changed"),
                )
                .expect("cell mutation"),
            Some(true)
        );
        let cached = spreadsheet
            .edit_protection
            .get()
            .expect("protection cached after first mutation");
        assert_eq!(*cached, (false, Vec::new()));
        drop(first);

        let mut second = spreadsheet.edit_cells().expect("second edit");
        let reused = spreadsheet
            .edit_protection
            .get()
            .expect("protection remains cached");
        assert!(ptr::eq(cached, reused));
        assert_eq!(source.reads(), after_open);
        assert_eq!(
            second
                .set_cell(
                    "Sheet1",
                    0,
                    0,
                    Cell::new(CellValue::Text("changed".to_string()), "changed"),
                )
                .expect("second cell mutation"),
            Some(true)
        );
        assert_eq!(second.changed_cells(), 1);
    }

    fn editable_package() -> Vec<u8> {
        let content = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:table table:name="Data"><table:table-row><table:table-cell office:value-type="string"><text:p>alpha</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell office:value-type="string"><text:p>beta</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
        );
        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer.set_mimetype(MIME).expect("ODS MIME");
        writer
            .add_file("content.xml", content.as_bytes())
            .expect("ODS content");
        writer.finish_to_bytes().expect("ODS package")
    }

    #[test]
    fn source_content_layout_is_scanned_once_and_shared_across_sequential_commits() {
        let source = Arc::new(CountingSource::new(editable_package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let after_open = source.reads();

        assert!(spreadsheet.content_layout.get().is_none());

        let mut first = spreadsheet.edit_cells().expect("first edit");
        first
            .set_cell(
                "Data",
                0,
                0,
                Cell::new(CellValue::Text("one".to_string()), "one"),
            )
            .expect("first set_cell");
        let first_commit = first.commit().expect("first commit");
        assert!(first_commit.diagnostics().changed());
        assert!(
            first_commit
                .package()
                .content_xml()
                .unwrap()
                .contains("one")
        );
        let cached = spreadsheet
            .content_layout
            .get()
            .expect("layout cached after first commit");
        assert_eq!(source.reads(), after_open);

        let mut second = spreadsheet.edit_cells().expect("second edit");
        second
            .set_cell(
                "Data",
                1,
                0,
                Cell::new(CellValue::Text("two".to_string()), "two"),
            )
            .expect("second set_cell");
        let second_commit = second.commit().expect("second commit");
        assert!(second_commit.diagnostics().changed());
        assert!(
            second_commit
                .package()
                .content_xml()
                .unwrap()
                .contains("two")
        );
        let reused = spreadsheet
            .content_layout
            .get()
            .expect("layout remains cached");
        assert!(ptr::eq(cached, reused));
        assert_eq!(source.reads(), after_open);
    }

    #[test]
    fn source_cell_locator_is_lazy_and_builds_at_threshold_without_source_reads() {
        let source = Arc::new(CountingSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let after_open = source.reads();

        assert!(spreadsheet.cell_locator.get().is_none());
        for _ in 0..(super::super::cell_locator::BUILD_QUERY_THRESHOLD - 1) {
            assert!(matches!(
                spreadsheet.cell("Sheet1", 0, 0),
                Ok(Some(crate::worksheet::CellView::Stored(_)))
            ));
        }
        assert!(spreadsheet.cell_locator.get().is_none());
        assert_eq!(source.reads(), after_open);

        assert!(matches!(
            spreadsheet.cell("Sheet1", 0, 0),
            Ok(Some(crate::worksheet::CellView::Stored(_)))
        ));
        assert!(matches!(spreadsheet.cell_locator.get(), Some(Some(_))));
        assert_eq!(source.reads(), after_open);
    }

    #[test]
    fn source_cell_batch_matches_scalar_and_observes_version_once_at_each_boundary() {
        let source = Arc::new(CountingSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let owned = crate::Workbook::from_bytes(package()).expect("owned ODS");
        let after_open_reads = source.reads();
        let after_open_versions = source.versions();
        let selectors = [
            CellSelector::new("Sheet1", 1, 1),
            CellSelector::new("Sheet1", 0, 0),
            CellSelector::new("Sheet1", 2, 0),
            CellSelector::new("Sheet2", 0, 0),
            CellSelector::new("Missing", 0, 0),
            CellSelector::new("Sheet1", 0, 0),
            CellSelector::new("Sheet1", usize::MAX, usize::MAX),
        ];

        let batch = spreadsheet
            .cell_batch(&selectors)
            .expect("source cell batch");
        let expected = selectors
            .iter()
            .map(|selector| owned.cell(selector.sheet_name(), selector.row(), selector.column()))
            .collect::<Vec<_>>();
        assert_eq!(batch, expected);
        assert_eq!(source.versions() - after_open_versions, 2);
        assert_eq!(source.reads(), after_open_reads);
    }

    #[test]
    fn source_cell_batch_empty_and_selector_bound_are_atomic_and_read_free() {
        let source = Arc::new(CountingSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let after_open_reads = source.reads();
        assert!(
            spreadsheet
                .cell_batch(&[])
                .expect("empty source cell batch")
                .is_empty()
        );
        assert_eq!(source.reads(), after_open_reads);

        let exact = (0..MAX_CELL_SELECTORS)
            .map(|index| match index % 4 {
                0 => CellSelector::new("Sheet1", 0, 0),
                1 => CellSelector::new("Sheet1", 0, 2),
                2 => CellSelector::new("Sheet2", 0, 0),
                _ => CellSelector::new("Missing", 0, 0),
            })
            .collect::<Vec<_>>();
        let before_exact_reads = source.reads();
        let before_exact_versions = source.versions();
        let values = spreadsheet
            .cell_batch(&exact)
            .expect("exact selector bound should succeed");
        assert_eq!(values.len(), MAX_CELL_SELECTORS);
        for (index, value) in values.iter().enumerate() {
            match index % 4 {
                0 => assert!(matches!(
                    value,
                    Some(crate::worksheet::CellView::Stored(cell)) if cell.text == "hello"
                )),
                1 | 2 => assert!(matches!(value, Some(crate::worksheet::CellView::Missing))),
                _ => assert_eq!(*value, None),
            }
        }
        assert_eq!(source.versions() - before_exact_versions, 2);
        assert_eq!(source.reads(), before_exact_reads);
        assert!(matches!(spreadsheet.cell_locator.get(), Some(Some(_))));

        let bounded_source = Arc::new(CountingSource::new(package()));
        let bounded =
            SourceBackedSpreadsheet::from_read_at(bounded_source.clone()).expect("source ODS");
        let bounded_reads = bounded_source.reads();
        let selectors = vec![CellSelector::new("Sheet1", 0, 0); MAX_CELL_SELECTORS + 1];
        let error = bounded.cell_batch(&selectors).expect_err("bound must fail");
        assert!(matches!(
            error,
            OdfError::Core(CoreError::InvalidFormat(message))
                if message.contains("selector safety limit")
        ));
        assert_eq!(bounded_source.reads(), bounded_reads);
        assert!(bounded.cell_locator.get().is_none());
    }

    #[test]
    fn source_cell_batch_prefers_stale_before_and_during_lookup() {
        let source = Arc::new(MutableSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let selectors = [CellSelector::new("Sheet1", 0, 0)];

        source.bump();
        assert!(matches!(
            spreadsheet.cell_batch(&selectors),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));

        let source = Arc::new(MutableSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        source.flip_after_next_version();
        assert!(matches!(
            spreadsheet.cell_batch(&selectors),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));
    }

    #[test]
    fn source_cell_batch_concurrent_lookup_preserves_pointer_identity() {
        fn assert_send_sync<T: Send + Sync>() {}
        assert_send_sync::<SourceBackedSpreadsheet>();

        let source = Arc::new(OwnedSource::new(package()));
        let spreadsheet =
            Arc::new(SourceBackedSpreadsheet::from_read_at(source).expect("source ODS"));
        let expected = match spreadsheet.sheets[0].cell_view(0, 0) {
            crate::worksheet::CellView::Stored(cell) => ptr::from_ref(cell) as usize,
            crate::worksheet::CellView::Missing => panic!("fixture cell"),
        };
        let selector = CellSelector::new("Sheet1", 0, 0);
        let threads = (0..8)
            .map(|_| {
                let spreadsheet = Arc::clone(&spreadsheet);
                std::thread::spawn(move || {
                    for _ in 0..super::super::cell_locator::BUILD_QUERY_THRESHOLD {
                        let result = spreadsheet
                            .cell_batch(&[selector])
                            .expect("source cell batch");
                        let Some(crate::worksheet::CellView::Stored(cell)) =
                            result.first().copied().flatten()
                        else {
                            panic!("fixture cell");
                        };
                        assert_eq!(ptr::from_ref(cell) as usize, expected);
                    }
                })
            })
            .collect::<Vec<_>>();
        for thread in threads {
            thread.join().expect("cell batch thread");
        }
        assert!(matches!(spreadsheet.cell_locator.get(), Some(Some(_))));
    }

    #[test]
    fn source_indexed_lookup_matches_linear_runs_for_repeated_empty_and_boundary_rows() {
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(package())))
                .expect("source ODS");

        for _ in 0..super::super::cell_locator::BUILD_QUERY_THRESHOLD {
            assert!(spreadsheet.cell("Sheet1", 0, 0).unwrap().is_some());
        }
        assert!(matches!(spreadsheet.cell_locator.get(), Some(Some(_))));

        for (sheet_name, row, column) in [
            ("Sheet1", 0, 0),
            ("Sheet1", 1, 1),
            ("Sheet1", 2, 0),
            ("Sheet1", 0, 2),
            ("Sheet1", usize::MAX, usize::MAX),
            ("Sheet2", 0, 0),
        ] {
            let sheet_index = spreadsheet
                .sheets
                .iter()
                .position(|sheet| sheet.name == sheet_name)
                .expect("fixture sheet");
            let expected = spreadsheet.sheets[sheet_index].cell_view(row, column);
            let actual = spreadsheet
                .cell(sheet_name, row, column)
                .expect("source cell")
                .expect("fixture sheet");
            match (expected, actual) {
                (crate::worksheet::CellView::Missing, crate::worksheet::CellView::Missing) => {},
                (
                    crate::worksheet::CellView::Stored(expected),
                    crate::worksheet::CellView::Stored(actual),
                ) => assert!(ptr::eq(expected, actual)),
                _ => panic!("indexed and direct cell views differ"),
            }
        }

        assert_eq!(spreadsheet.cell("missing", 0, 0).unwrap(), None);
    }

    #[test]
    fn source_cell_locator_zero_budget_falls_back_permanently_to_linear_lookup() {
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(package())))
                .expect("source ODS");
        let locator =
            super::super::cell_locator::CellLocator::try_build_with_budget(&spreadsheet.sheets, 0);
        assert!(locator.is_none());
        assert!(spreadsheet.cell_locator.set(locator).is_ok());

        for _ in 0..(super::super::cell_locator::BUILD_QUERY_THRESHOLD * 2) {
            assert!(matches!(
                spreadsheet.cell("Sheet1", 0, 0),
                Ok(Some(crate::worksheet::CellView::Stored(_)))
            ));
        }
        assert!(matches!(spreadsheet.cell_locator.get(), Some(None)));
        assert_eq!(spreadsheet.cell_queries.load(Ordering::Relaxed), 0);
    }

    #[test]
    fn source_concurrent_first_cell_locator_build_is_shared_and_preserves_identity() {
        fn assert_send_sync<T: Send + Sync>() {}
        assert_send_sync::<SourceBackedSpreadsheet>();

        let spreadsheet = Arc::new(
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(package())))
                .expect("source ODS"),
        );
        let expected = match spreadsheet.sheets[0].cell_view(0, 0) {
            crate::worksheet::CellView::Stored(cell) => ptr::from_ref(cell) as usize,
            crate::worksheet::CellView::Missing => panic!("fixture cell"),
        };

        let threads = (0..8)
            .map(|_| {
                let spreadsheet = Arc::clone(&spreadsheet);
                std::thread::spawn(move || {
                    for _ in 0..super::super::cell_locator::BUILD_QUERY_THRESHOLD {
                        let Ok(Some(crate::worksheet::CellView::Stored(cell))) =
                            spreadsheet.cell("Sheet1", 0, 0)
                        else {
                            panic!("fixture cell");
                        };
                        assert_eq!(ptr::from_ref(cell) as usize, expected);
                    }
                })
            })
            .collect::<Vec<_>>();
        for thread in threads {
            thread.join().expect("cell lookup thread");
        }
        assert!(matches!(spreadsheet.cell_locator.get(), Some(Some(_))));
    }

    #[test]
    fn source_indexed_cell_lookup_rejects_stale_source() {
        let source = Arc::new(MutableSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        for _ in 0..super::super::cell_locator::BUILD_QUERY_THRESHOLD {
            assert!(spreadsheet.cell("Sheet1", 0, 0).unwrap().is_some());
        }
        assert!(matches!(spreadsheet.cell_locator.get(), Some(Some(_))));

        source.bump();
        assert!(matches!(
            spreadsheet.cell("Sheet1", 0, 0),
            Err(OdfError::Core(CoreError::SourceChanged { .. }))
        ));
    }

    #[test]
    fn selected_media_read_is_deferred_to_member_access() {
        let source = Arc::new(CountingSource::new(package()));
        let spreadsheet =
            SourceBackedSpreadsheet::from_read_at(source.clone()).expect("source ODS");
        let after_open = source.reads();
        let range_start = source.range_count();
        assert_eq!(spreadsheet.sheet_count().unwrap(), 2);
        assert_eq!(source.reads(), after_open);
        assert_eq!(
            spreadsheet.media_data("Pictures/sample.bin").unwrap(),
            Some(b"media".to_vec())
        );
        assert!(source.reads() > after_open);
        let media_ranges = source.ranges_since(range_start);
        assert!(!media_ranges.is_empty());
        assert!(media_ranges.iter().any(|(offset, length)| {
            *offset > 0 && *length > 0 && *length < source.bytes.len().unwrap() as usize
        }));
    }

    #[test]
    fn source_limits_fail_closed() {
        let bytes = package();
        let limits = litchi_odf_common::SourceLimits::builder()
            .max_input_bytes(1)
            .unwrap()
            .build()
            .unwrap();
        assert!(matches!(
            SourceBackedSpreadsheet::from_read_at_with_options(
                Arc::new(OwnedSource::new(bytes.clone())),
                litchi_odf_common::OpenOptions::new().source_limits(limits),
            ),
            Err(litchi_odf_common::Error::Limit { .. })
        ));
    }

    #[cfg(feature = "encryption")]
    #[test]
    fn source_passwords_fail_closed() {
        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer.set_mimetype(MIME).expect("ODS MIME");
        writer
            .set_encryption(
                "source-password",
                litchi_odf_common::core::Profile::compatible(),
            )
            .expect("encryption profile");
        let content = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:table table:name="Sheet1"/></office:spreadsheet></office:body></office:document-content>"#
        );
        writer
            .add_file("content.xml", content.as_bytes())
            .expect("encrypted content");
        let encrypted = writer.finish_to_bytes().expect("encrypted package");
        assert!(
            SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(encrypted.clone(),)))
                .is_err()
        );
        assert!(
            SourceBackedSpreadsheet::from_read_at_with_password(
                Arc::new(OwnedSource::new(encrypted.clone())),
                "wrong",
            )
            .is_err()
        );
        assert!(
            SourceBackedSpreadsheet::from_read_at_with_password(
                Arc::new(OwnedSource::new(encrypted)),
                "source-password",
            )
            .is_ok()
        );
    }

    #[cfg(feature = "encryption")]
    #[test]
    fn owned_and_source_reject_manifest_aliases_before_password_use() {
        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer.set_mimetype(MIME).expect("ODS MIME");
        writer
            .set_encryption(
                "manifest-password",
                litchi_odf_common::core::Profile::compatible(),
            )
            .expect("encryption profile");
        let content = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:table table:name="Sheet1"/></office:spreadsheet></office:body></office:document-content>"#
        );
        writer
            .add_file("content.xml", content.as_bytes())
            .expect("encrypted content");
        let canonical = writer.finish_to_bytes().expect("encrypted package");

        for alias in [
            "/content.xml",
            "./content.xml",
            "foo/../content.xml",
            "content%2Exml",
            "content.xml?cache=1",
            "content.xml#fragment",
            "C:content.xml",
            "foo:content.xml",
        ] {
            let aliased = rewrite_manifest_content_path(&canonical, alias);
            assert!(
                SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(aliased.clone())))
                    .is_err(),
                "source open must reject manifest alias {alias}"
            );
            assert!(
                SourceBackedSpreadsheet::from_read_at_with_password(
                    Arc::new(OwnedSource::new(aliased.clone())),
                    "wrong",
                )
                .is_err(),
                "source wrong-password open must reject manifest alias {alias}"
            );
            assert!(
                crate::Workbook::from_bytes(aliased.clone()).is_err(),
                "owned open must reject manifest alias {alias}"
            );
            assert!(
                crate::Package::from_bytes_with_password(&aliased, "wrong").is_err(),
                "owned wrong-password open must reject manifest alias {alias}"
            );
        }

        assert!(
            SourceBackedSpreadsheet::from_read_at_with_password(
                Arc::new(OwnedSource::new(canonical.clone())),
                "manifest-password",
            )
            .is_ok()
        );
        assert!(crate::Package::from_bytes_with_password(&canonical, "manifest-password").is_ok());
    }

    #[cfg(feature = "encryption")]
    fn rewrite_manifest_content_path(bytes: &[u8], path: &str) -> Vec<u8> {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("encrypted ZIP");
        let mut output = Cursor::new(Vec::new());
        {
            let mut writer = ZipWriter::new(&mut output);
            let options =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
            for index in 0..archive.len() {
                let (name, mut data) = {
                    let mut entry = archive.by_index(index).expect("ZIP entry");
                    let name = entry.name().expect("valid ZIP member name").into_owned();
                    let mut data = Vec::new();
                    entry.read_to_end(&mut data).expect("ZIP entry bytes");
                    (name, data)
                };
                if name == "META-INF/manifest.xml" {
                    let manifest = String::from_utf8(data).expect("manifest UTF-8");
                    let needle = r#"manifest:full-path="content.xml""#;
                    let replacement = format!(r#"manifest:full-path="{path}""#);
                    assert!(manifest.contains(needle));
                    data = manifest.replace(needle, &replacement).into_bytes();
                }
                writer.start_file(name, options).expect("ZIP entry");
                writer.write_all(&data).expect("ZIP entry bytes");
            }
            writer.finish().expect("rewritten ZIP");
        }
        output.into_inner()
    }

    struct CountingSource {
        bytes: OwnedSource,
        reads: AtomicUsize,
        versions: AtomicUsize,
        ranges: std::sync::Mutex<Vec<(u64, usize)>>,
    }

    impl CountingSource {
        fn new(bytes: Vec<u8>) -> Self {
            Self {
                bytes: OwnedSource::new(bytes),
                reads: AtomicUsize::new(0),
                versions: AtomicUsize::new(0),
                ranges: std::sync::Mutex::new(Vec::new()),
            }
        }

        fn reads(&self) -> usize {
            self.reads.load(Ordering::Relaxed)
        }

        fn versions(&self) -> usize {
            self.versions.load(Ordering::Relaxed)
        }

        fn range_count(&self) -> usize {
            self.ranges.lock().expect("range lock").len()
        }

        fn ranges_since(&self, start: usize) -> Vec<(u64, usize)> {
            self.ranges
                .lock()
                .expect("range lock")
                .get(start..)
                .unwrap_or_default()
                .to_vec()
        }
    }

    impl ReadAt for CountingSource {
        fn len(&self) -> std::io::Result<u64> {
            self.bytes.len()
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> std::io::Result<usize> {
            self.reads.fetch_add(1, Ordering::Relaxed);
            let read = self.bytes.read_at(offset, output)?;
            self.ranges
                .lock()
                .map_err(|_| std::io::Error::other("range lock poisoned"))?
                .push((offset, read));
            Ok(read)
        }

        fn version(&self) -> std::io::Result<SourceVersion> {
            self.versions.fetch_add(1, Ordering::Relaxed);
            self.bytes.version()
        }
    }

    struct MutableSource {
        bytes: Arc<Vec<u8>>,
        revision: AtomicU64,
        flip_after_version: std::sync::atomic::AtomicBool,
    }

    impl MutableSource {
        fn new(bytes: Vec<u8>) -> Self {
            Self {
                bytes: Arc::new(bytes),
                revision: AtomicU64::new(0),
                flip_after_version: std::sync::atomic::AtomicBool::new(false),
            }
        }

        fn bump(&self) {
            self.revision.fetch_add(1, Ordering::Relaxed);
        }

        fn flip_after_next_version(&self) {
            self.flip_after_version.store(true, Ordering::Relaxed);
        }
    }

    impl ReadAt for MutableSource {
        fn len(&self) -> std::io::Result<u64> {
            u64::try_from(self.bytes.len())
                .map_err(|_| std::io::Error::other("source length does not fit u64"))
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> std::io::Result<usize> {
            let start = usize::try_from(offset).unwrap_or(usize::MAX);
            let Some(input) = self.bytes.get(start..) else {
                return Ok(0);
            };
            let count = input.len().min(output.len());
            output[..count].copy_from_slice(&input[..count]);
            Ok(count)
        }

        fn version(&self) -> std::io::Result<SourceVersion> {
            let revision = self.revision.load(Ordering::Relaxed);
            let value = SourceVersion::new(0x4f44, revision);
            if self.flip_after_version.swap(false, Ordering::Relaxed) {
                self.revision.fetch_add(1, Ordering::Relaxed);
            }
            Ok(value)
        }
    }
}
