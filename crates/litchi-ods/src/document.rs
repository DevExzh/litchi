//! Unified, source-bound ODS package transactions and durable patches.

#![deny(
    clippy::cast_possible_truncation,
    clippy::expect_used,
    clippy::panic,
    clippy::unreachable,
    clippy::unwrap_used
)]

mod bands;
mod structure;
pub use structure::ColumnEdit;
mod chart;
mod conditional;
use crate::advanced::sheet_features::maps::Projection;
mod drawing;
pub use drawing::PictureBatch;

use std::{
    collections::{BTreeMap, BTreeSet},
    fmt,
    sync::{Arc, OnceLock},
};

use litchi_core::{
    BlobBundle, BlobLimits, CompositionLimits, ConflictSet, DiagnosticFingerprint,
    Error as CoreError, History as CoreHistory, HistoryLimits, JoinedSubEdits, MergeChoice,
    Patch as CorePatch, PatchError, PatchLimits, PatchOperation, Result as CoreResult, Reversible,
    ReversibleOperation, SubEdit, SubEditConflict, SubEditJoinFailure, ThreeWayMergePlan,
};
/// The family error of package-level verbs, [`Edit::commit`] and
/// [`Package::apply`]: typed limits plus the common-core payload.
pub use litchi_odf_common::Error;
use litchi_odf_common::Error as PackageError;

type FamilyResult<T> = Result<T, PackageError>;
pub use litchi_odf_common::{LimitKind, OpenOptions, XmlStreamLimits};
use litchi_odf_common::{
    core::{PackageWriter, Profile, XmlSourcePart, XmlSplicePublication},
    package::{Addition, raw_identical_members, rebuild_package},
};
use serde_json::{Value, json};

use crate::package::Archive;

mod runs;

pub use crate::advanced::{
    BoundFormControl, CellProperties, CellStyle, CellStyleNode, ChartObject, DataStyleNode,
    Drawing, DrawingFrame, DrawingGeometry, DrawingGeometryKind, DrawingGroup, DrawingPoint,
    DrawingPolygon, DrawingTextBox, EffectiveCellStyle, FormControl, FormControlKind, FormEvent,
    LogicalRowOperation, NumberStyleNode, RichFormControl, RichRun, RichText, StyleGraph,
    TextProperties, TextStyleNode,
};

// The extended data-style vocabulary is additive to the established closed
// style graph.  Re-export the source-qualified names at the document boundary
// so callers do not have to know which owner module performs the XML scan.
pub use crate::data_style::{
    Entry as DataStyleDefinition, Family as DataStyleFamily, Graph as StyleGraphExtension,
    Op as DataStyleAttributeOp, Owner as DataStyleOwner, Patch as DataStyleAttributePatch,
    Resolution as DecimalPlacesResolution, Selector as DataStyleSelector,
};

/// Final position of a worksheet after one checked move.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum SheetPosition {
    /// Move the selected worksheet to the first position.
    First,
    /// Move the selected worksheet to the last position.
    Last,
    /// Move the selected worksheet to this final zero-based position.
    Index(usize),
}

const FORMAT: &str = "litchi.ods.document";
const MAX_PATH_BYTES: usize = 4_096;
const DOCUMENT_SIGNATURE_PATH: &str = "META-INF/documentsignatures.xml";
const MACRO_SIGNATURE_PATH: &str = "META-INF/macrosignatures.xml";
const CORE_PATHS: [&str; 7] = [
    "mimetype",
    "content.xml",
    "styles.xml",
    "meta.xml",
    "settings.xml",
    "manifest.rdf",
    "META-INF/manifest.xml",
];

/// Finite bounds for one unified package transaction.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Limits {
    package_bytes: usize,
    resources: usize,
    resource_bytes: usize,
    patch: PatchLimits,
    composition: CompositionLimits,
    history: HistoryLimits,
}

impl Limits {
    /// Construct explicit package, transfer, patch, composition, and history bounds.
    #[must_use]
    pub const fn new(
        max_package_bytes: usize,
        max_resources: usize,
        max_resource_bytes: usize,
        patch: PatchLimits,
        composition: CompositionLimits,
        history: HistoryLimits,
    ) -> Self {
        Self {
            package_bytes: max_package_bytes,
            resources: max_resources,
            resource_bytes: max_resource_bytes,
            patch,
            composition,
            history,
        }
    }

    /// Maximum accepted exact package byte length.
    #[must_use]
    pub const fn max_package_bytes(self) -> usize {
        self.package_bytes
    }

    /// Maximum retained auxiliary package members.
    #[must_use]
    pub const fn max_resources(self) -> usize {
        self.resources
    }

    /// Maximum byte length of one transferred resource.
    #[must_use]
    pub const fn max_resource_bytes(self) -> usize {
        self.resource_bytes
    }

    /// Durable semantic-patch bounds.
    #[must_use]
    pub const fn patch(self) -> PatchLimits {
        self.patch
    }

    /// Independent-sub-edit composition bounds.
    #[must_use]
    pub const fn composition(self) -> CompositionLimits {
        self.composition
    }

    /// Undo/redo retention bounds.
    #[must_use]
    pub const fn history(self) -> HistoryLimits {
        self.history
    }
}

impl Default for Limits {
    fn default() -> Self {
        Self {
            package_bytes: 64 * 1024 * 1024,
            resources: 4_096,
            resource_bytes: 32 * 1024 * 1024,
            patch: PatchLimits::new(
                BlobLimits::new(1, 64 * 1024 * 1024, 64 * 1024 * 1024),
                180 * 1024 * 1024,
                256,
                8,
                MAX_PATH_BYTES,
                2 * 1024 * 1024,
            ),
            composition: CompositionLimits::new(64, 512, 8_192, 512),
            history: HistoryLimits::new(32, 512 * 1024 * 1024),
        }
    }
}

/// The immutable owner of one packaged ODS artifact.
///
/// `Package` owns every state verb: ingress (`open*`, `from_bytes*`,
/// `from_reader*`), the primary [`Edit`] transaction, patch application and
/// output (`save`, `save_with_durability`, `to_bytes`, `write_to`). It is
/// cheap to clone; clones share the exact bytes, the validated archive index
/// and the [`crate::Workbook`] projection. A commit publishes a new package
/// and never mutates its source.
#[derive(Clone)]
pub struct Package {
    source: Arc<Vec<u8>>,
    // The package/index is immutable and internally Arc-backed.  Retain the
    // validated owner next to the exact source bytes so reads, edits, and
    // publication handoffs do not rebuild the ZIP index for every operation.
    package: Arc<Archive>,
    limits: Limits,
    /// The caller-selected raw XML policy retained for projections and
    /// replayed parses.  It is independent of the transaction limits above.
    xml_limits: XmlStreamLimits,
    /// Whether `package` retains a caller credential (password ingress).
    credentialed: bool,
    /// The read-only projection of exactly these bytes, parsed at open and
    /// on first use for freshly built packages.
    workbook: Arc<OnceLock<crate::Workbook>>,
}

impl fmt::Debug for Package {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Package")
            .field("source_bytes", &self.source.len())
            .field("limits", &self.limits)
            .finish_non_exhaustive()
    }
}

/// Options for one primary [`Edit`] started by [`Package::edit_with_options`].
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[must_use]
pub struct EditOptions {
    limits: Limits,
}

impl EditOptions {
    /// The default transaction bounds.
    pub fn new() -> Self {
        Self::default()
    }

    /// Select the transaction, patch, composition and history bounds.
    pub const fn limits(mut self, limits: Limits) -> Self {
        self.limits = limits;
        self
    }

    /// The selected transaction, patch, composition and history bounds.
    pub const fn limits_value(&self) -> Limits {
        self.limits
    }
}

impl Package {
    /// Read the first Calc view from settings.xml when present.
    ///
    /// # Errors
    /// Returns an error for unreadable settings or a limit violation.
    pub fn view_settings(&self) -> FamilyResult<Option<crate::settings::View>> {
        let package = self.owned_package();
        if !package.has_file("settings.xml")? {
            return Ok(None);
        }
        let bytes = package.get_file("settings.xml")?;
        let xml = std::str::from_utf8(&bytes)
            .map_err(|_| invalid_error("invalid ODS settings.xml encoding"))?;
        crate::settings::View::parse(xml, self.xml_limits).map(Some)
    }

    /// The retained physical package (metadata transactions).
    pub(crate) fn owned_package(&self) -> &litchi_odf_common::OwnedPackage {
        self.package.package()
    }

    /// Adopt bytes a metadata commit published, under this package's limits.
    pub(crate) fn adopt_metadata_bytes(&self, bytes: Vec<u8>) -> CoreResult<Self> {
        let package = Self::from_vec_with(bytes, self.limits, self.xml_limits)?;
        validate_resource_count(&package.package, self.limits)?;
        Ok(package)
    }

    /// Create the minimal valid spreadsheet: one empty worksheet named
    /// `Sheet1`, as a spreadsheet application authors a new document.
    ///
    /// # Errors
    ///
    /// Returns an error only when the fixed minimal package cannot be built.
    pub fn new() -> FamilyResult<Self> {
        let mut builder = crate::Builder::new();
        builder.add_sheet(crate::Sheet::new("Sheet1")?)?;
        builder.build()
    }

    /// Open an ODS package from a path with the default [`OpenOptions`].
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::Limit`] when a source dimension is exceeded and
    /// [`PackageError::Core`] for I/O, archive or family-validation failures.
    pub fn open(path: impl AsRef<std::path::Path>) -> FamilyResult<Self> {
        Self::open_with_options(path, OpenOptions::new())
    }

    /// Open an ODS package from a path under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn open_with_options(
        path: impl AsRef<std::path::Path>,
        options: OpenOptions,
    ) -> FamilyResult<Self> {
        Self::from_reader_with_options(litchi_core::source::open_input_file(path)?, options)
    }

    /// Open a password-encrypted ODS package from a path.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn open_with_password(
        path: impl AsRef<std::path::Path>,
        password: impl Into<String>,
    ) -> FamilyResult<Self> {
        Self::open_with_password_and_options(path, password, OpenOptions::new())
    }

    /// Open a password-encrypted ODS package under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn open_with_password_and_options(
        path: impl AsRef<std::path::Path>,
        password: impl Into<String>,
        options: OpenOptions,
    ) -> FamilyResult<Self> {
        let password = zeroize::Zeroizing::new(password.into());
        let owned = litchi_odf_common::OwnedPackage::from_reader_with_password_and_options(
            litchi_core::source::open_input_file(path)?,
            password.as_str(),
            options,
        )?;
        Self::from_opened(owned, true, options)
    }

    /// Open an ODS package from bytes (the bytes are copied).
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_bytes(bytes: &[u8]) -> FamilyResult<Self> {
        Self::from_bytes_with_options(bytes, OpenOptions::new())
    }

    /// Open an ODS package from bytes under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_bytes_with_options(bytes: &[u8], options: OpenOptions) -> FamilyResult<Self> {
        let limits = options.source_limits_value();
        check_input_bytes(bytes.len(), limits)?;
        let bytes = copy_bytes(bytes)?;
        // Let the prepared detector perform the local MIME probe exactly
        // once; a matching ODS result transfers its indexed archive and a
        // rejected probe recovers the allocation for the ordinary owner.
        let archive = match litchi_odf_common::detect::prepared_or_original(bytes, limits) {
            Ok(prepared) => Archive::take_prepared(prepared)?,
            Err(bytes) => litchi_odf_common::OwnedPackage::from_bytes_with_options(
                bytes,
                OpenOptions::new().source_limits(limits),
            )?,
        };
        Self::from_opened(archive, false, options)
    }

    /// Open a password-encrypted ODS package from bytes.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_bytes_with_password(
        bytes: &[u8],
        password: impl Into<String>,
    ) -> FamilyResult<Self> {
        Self::from_bytes_with_password_and_options(bytes, password, OpenOptions::new())
    }

    /// Open a password-encrypted ODS package from bytes under caller-selected
    /// limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_bytes_with_password_and_options(
        bytes: &[u8],
        password: impl Into<String>,
        options: OpenOptions,
    ) -> FamilyResult<Self> {
        let password = zeroize::Zeroizing::new(password.into());
        let limits = options.source_limits_value();
        check_input_bytes(bytes.len(), limits)?;
        let owned = litchi_odf_common::OwnedPackage::from_bytes_with_password_and_options(
            copy_bytes(bytes)?,
            password.as_str(),
            OpenOptions::new().source_limits(limits),
        )?;
        Self::from_opened(owned, true, options)
    }

    /// Open an ODS package from a reader with the default [`OpenOptions`].
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_reader(reader: impl std::io::Read) -> FamilyResult<Self> {
        Self::from_reader_with_options(reader, OpenOptions::new())
    }

    /// Open an ODS package from a reader under caller-selected limits. The
    /// reader is consumed through an input-limit guard before indexing.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_reader_with_options(
        reader: impl std::io::Read,
        options: OpenOptions,
    ) -> FamilyResult<Self> {
        let owned = litchi_odf_common::OwnedPackage::from_reader_with_options(reader, options)?;
        Self::from_opened(owned, false, options)
    }

    /// Adopt a packaged ODF result prepared by smart detection, reusing its
    /// validated archive index.
    ///
    /// # Errors
    ///
    /// Returns [`CoreError::UnexpectedFormat`] (as [`PackageError::Core`]) when the
    /// prepared package is another family.
    pub fn from_prepared_package(
        prepared: litchi_odf_common::PreparedPackage,
    ) -> FamilyResult<Self> {
        Self::from_prepared_package_with_options(prepared, OpenOptions::new())
    }

    /// Adopt a prepared package under the semantic limits in `options`.
    /// The source limits were applied when the archive was prepared; its
    /// existing index and source allocation are reused.
    ///
    /// # Errors
    ///
    /// As [`Self::from_prepared_package`], plus a typed semantic limit failure.
    pub fn from_prepared_package_with_options(
        prepared: litchi_odf_common::PreparedPackage,
        options: OpenOptions,
    ) -> FamilyResult<Self> {
        if prepared.format() != litchi_core::detection::FileFormat::Ods {
            return Err(CoreError::UnexpectedFormat {
                detected: prepared.format(),
            }
            .into());
        }
        Self::from_opened(prepared.into_package(), false, options)
    }

    fn from_opened(
        owned: litchi_odf_common::OwnedPackage,
        credentialed: bool,
        options: OpenOptions,
    ) -> FamilyResult<Self> {
        let semantic = options.semantic_limits_value();
        let xml_limits = options.xml_limits_value();
        let (archive, workbook) = if semantic.is_default()
            && xml_limits == XmlStreamLimits::owner_default_value()
        {
            Archive::open_workbook(owned)?
        } else {
            let archive = Arc::new(Archive::from_owned_package_with_xml_limits(
                owned, xml_limits,
            )?);
            if !semantic.is_default() {
                let reader = archive.package().package()?;
                if let Some(size) = reader.member_materialized_size("content.xml")? {
                    semantic.check(litchi_odf_common::SemanticLimitKind::ContentBytes, size)?;
                }
                if let Some(size) = reader.member_materialized_size("styles.xml")? {
                    semantic.check(litchi_odf_common::SemanticLimitKind::StylesBytes, size)?;
                }
            }
            let workbook = crate::Workbook::from_shared_package(Arc::clone(&archive), xml_limits)?;
            (archive, workbook)
        };
        if !semantic.is_default() {
            semantic.check(
                litchi_odf_common::SemanticLimitKind::Units,
                u64::try_from(workbook.sheet_count()).unwrap_or(u64::MAX),
            )?;
        }
        Ok(Self {
            source: archive.shared_bytes_owner(),
            package: archive,
            limits: Limits::default(),
            xml_limits,
            credentialed,
            workbook: Arc::new(OnceLock::from(workbook)),
        })
    }

    /// Adopt a package materialized from a source-backed owner, which may
    /// retain the caller's credential for reading encrypted parts.
    pub(crate) fn from_materialized(
        owned: litchi_odf_common::OwnedPackage,
        options: OpenOptions,
    ) -> CoreResult<Self> {
        Ok(Self::from_opened(owned, true, options)?)
    }

    /// Adopt complete bytes written by the crate's own authoring codecs. The
    /// archive is indexed and the family parts validated now; the projection
    /// is parsed on first use.
    pub(crate) fn from_authored(bytes: Vec<u8>) -> CoreResult<Self> {
        let source = Arc::new(bytes);
        let package = Arc::new(Archive::from_shared_bytes_with_xml_limits(
            Arc::clone(&source),
            XmlStreamLimits::owner_default_value(),
        )?);
        Ok(Self {
            source,
            package,
            limits: Limits::default(),
            xml_limits: XmlStreamLimits::owner_default_value(),
            credentialed: false,
            workbook: Arc::new(OnceLock::new()),
        })
    }

    /// Reopen complete bytes as a validated, credential-free transaction
    /// owner under explicit bounds.
    pub(crate) fn from_vec_with(
        source: Vec<u8>,
        limits: Limits,
        xml_limits: XmlStreamLimits,
    ) -> CoreResult<Self> {
        Self::from_arc(Arc::new(source), limits, xml_limits)
    }

    fn from_arc(
        source: Arc<Vec<u8>>,
        limits: Limits,
        xml_limits: XmlStreamLimits,
    ) -> CoreResult<Self> {
        validate_package_size(source.len(), limits)?;
        let package = Archive::from_shared_bytes_with_xml_limits(Arc::clone(&source), xml_limits)?;
        if package
            .package()
            .package()?
            .manifest()
            .has_encrypted_entries()
        {
            return invalid(
                "ODS encrypted sources require an explicit credential-retaining transaction",
            );
        }
        let package = Arc::new(package);
        let workbook = crate::Workbook::from_shared_package(Arc::clone(&package), xml_limits)?;
        Ok(Self {
            source,
            package,
            limits,
            xml_limits,
            credentialed: false,
            workbook: Arc::new(OnceLock::from(workbook)),
        })
    }

    /// Adopt an already credential-free immutable package owner.
    pub(crate) fn from_shared_package(
        package: Arc<Archive>,
        limits: Limits,
        xml_limits: XmlStreamLimits,
    ) -> CoreResult<Self> {
        let source = package.shared_bytes_owner();
        validate_package_size(source.len(), limits)?;
        // A password-bearing facade package must not be captured by this
        // cloneable, credential-free snapshot.  The previous byte-ingress
        // handoff rejected encrypted sources here as well; retain that
        // security/fallback boundary instead of silently retaining or
        // cloning credentials.
        if package
            .package()
            .package()?
            .manifest()
            .has_encrypted_entries()
        {
            return invalid(
                "ODS encrypted sources require an explicit credential-retaining transaction",
            );
        }
        let workbook = crate::Workbook::from_shared_package(Arc::clone(&package), xml_limits)?;
        Ok(Self {
            source,
            package,
            limits,
            xml_limits,
            credentialed: false,
            workbook: Arc::new(OnceLock::from(workbook)),
        })
    }

    /// The owned read-only projection of this package (one reference-count
    /// increment once parsed).
    ///
    /// # Errors
    ///
    /// Returns the parse failure of a freshly built package whose projection
    /// has not been parsed yet; opened and committed packages never fail.
    pub fn workbook(&self) -> FamilyResult<crate::Workbook> {
        if let Some(workbook) = self.workbook.get() {
            return Ok(workbook.clone());
        }
        let workbook =
            crate::Workbook::from_shared_package(Arc::clone(&self.package), self.xml_limits)?;
        Ok(self.workbook.get_or_init(|| workbook).clone())
    }

    /// Repairs tolerated while this package was opened.
    ///
    /// # Errors
    ///
    /// As [`Self::workbook`].
    pub fn tolerance_report(&self) -> FamilyResult<litchi_odf_common::leniency::ToleranceReport> {
        Ok(self.workbook()?.tolerance_report().clone())
    }

    /// Apply a primary-transaction patch to this exact package.
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::PatchConflict`] when this package is not
    /// byte-identical to the patch source, or an error when the default
    /// security policy refuses a changed write on a signed, encrypted or
    /// protected source.
    pub fn apply(&self, patch: &Patch) -> FamilyResult<Commit> {
        self.apply_with_security(patch, SecurityWritePolicy::default())
    }

    /// Apply a primary-transaction patch under an explicit
    /// signature/encryption write policy.
    ///
    /// # Errors
    ///
    /// As [`Self::apply`], with the selected policy.
    pub fn apply_with_security(
        &self,
        patch: &Patch,
        policy: SecurityWritePolicy,
    ) -> FamilyResult<Commit> {
        if !patch.is_applicable_to(self) {
            return Err(PackageError::patch_conflict(
                "ods.apply",
                "the package is not the patch source",
            ));
        }
        Ok(patch.apply_with_security(self, policy)?)
    }

    /// Atomically replace `path` with this package (full durability).
    ///
    /// The artifact is staged in a sibling temporary file and published with
    /// one rename; a failure before publication leaves the destination
    /// unchanged.
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::Core`] carrying the I/O failure.
    pub fn save(&self, path: impl AsRef<std::path::Path>) -> FamilyResult<()> {
        self.save_with_durability(path, litchi_core::Durability::Full)
    }

    /// Atomically replace `path` with this package under explicit durability.
    ///
    /// # Errors
    ///
    /// As [`Self::save`].
    pub fn save_with_durability(
        &self,
        path: impl AsRef<std::path::Path>,
        durability: litchi_core::Durability,
    ) -> FamilyResult<()> {
        litchi_odf_common::publish::save_bytes(path.as_ref(), self.as_bytes(), durability)
    }

    /// Copy the exact package bytes.
    ///
    /// # Errors
    ///
    /// Returns an allocation failure.
    pub fn to_bytes(&self) -> FamilyResult<Vec<u8>> {
        Ok(copy_bytes(self.as_bytes())?)
    }

    /// Write the exact package bytes to a stream.
    ///
    /// # Errors
    ///
    /// Returns the stream's I/O failure.
    pub fn write_to(&self, mut writer: impl std::io::Write) -> FamilyResult<()> {
        writer.write_all(self.as_bytes())?;
        Ok(())
    }

    /// Borrow the exact package bytes.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.source
    }

    /// Return the identity of the immutable archive index retained by this
    /// snapshot.  This is diagnostic-only and is not a physical package ID in
    /// ordinary CRUD APIs.
    #[doc(hidden)]
    #[must_use]
    pub fn prepared_index_identity(&self) -> usize {
        self.package.prepared_index_identity()
    }

    /// Bounds retained by this snapshot.
    #[must_use]
    pub const fn limits(&self) -> Limits {
        self.limits
    }

    /// Content-free diagnostic fingerprint of the exact package.
    #[must_use]
    pub fn fingerprint(&self) -> DiagnosticFingerprint {
        DiagnosticFingerprint::of(&self.source)
    }

    /// Read one bounded auxiliary resource.
    ///
    /// # Errors
    ///
    /// Returns an error when the path is reserved, missing package metadata is malformed, or the
    /// resource exceeds the retained transfer bound.
    pub fn resource(&self, path: &str) -> FamilyResult<Option<Resource>> {
        validate_resource_path(path)?;
        let package = Arc::clone(&self.package);
        if !package.package().has_file(path)? {
            return Ok(None);
        }
        let bytes = package.package().get_file(path)?;
        validate_resource_size(bytes.len(), self.limits)?;
        let media_type = package
            .package()
            .package()?
            .manifest()
            .get_media_type(path)
            .unwrap_or("application/octet-stream")
            .to_string();
        Ok(Some(Resource {
            path: path.to_string(),
            media_type,
            bytes: Arc::from(bytes),
        }))
    }

    /// Report explicit cryptographic write capability/refusal states for this source.
    ///
    /// # Errors
    ///
    /// Returns an error when package security metadata is malformed.
    pub fn security_capabilities(&self) -> FamilyResult<SecurityCapabilities> {
        let package = Arc::clone(&self.package);
        let reader = package.package().package()?;
        let signed =
            reader.has_file(DOCUMENT_SIGNATURE_PATH) || reader.has_file(MACRO_SIGNATURE_PATH);
        let encrypted = reader.manifest().has_encrypted_entries();
        Ok(SecurityCapabilities {
            encrypt: if encrypted || !cfg!(feature = "encryption") {
                SecurityCapability::RefusedUnsupported
            } else {
                SecurityCapability::Available
            },
            sign: SecurityCapability::RefusedUnsupported,
            resign: if signed {
                SecurityCapability::RefusedUnsupported
            } else {
                SecurityCapability::NotApplicable
            },
            decrypt: if encrypted {
                SecurityCapability::RefusedCredentialsRequired
            } else {
                SecurityCapability::NotApplicable
            },
            reencrypt: if encrypted {
                SecurityCapability::RefusedUnsupported
            } else {
                SecurityCapability::NotApplicable
            },
        })
    }

    /// Resolve inherited cell-style properties across `styles.xml` and content automatic styles.
    ///
    /// Content automatic styles take precedence over same-named common styles. Unsupported
    /// property vocabulary remains inert while the supported cell/text projection is resolved.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing/cyclic style or malformed package XML.
    pub fn effective_cell_style(&self, name: &str) -> FamilyResult<EffectiveCellStyle> {
        Ok(crate::advanced::resolve_package_cell_style(
            &self.cell_formats()?,
            name,
        )?)
    }

    fn cell_formats(&self) -> FamilyResult<crate::advanced::CellFormats> {
        crate::advanced::CellFormats::read(
            self.package.content_xml(),
            self.package.styles_xml(),
            self.xml_limits,
        )
    }

    /// Check a cell style reference without constructing the merged properties.
    ///
    /// # Errors
    /// Returns an error for a missing or cyclic style or malformed style XML.
    pub fn validate_cell_style(&self, name: &str) -> FamilyResult<()> {
        self.cell_formats()?.checked_lineage(name)?;
        Ok(())
    }

    /// Resolve the data-style definition selected by an effective table-cell
    /// style.  The legacy [`EffectiveCellStyle::data_style`] name remains in
    /// the projection; this companion accessor resolves that name against the
    /// content automatic-style owner and then the read-only common-style
    /// owner.
    ///
    /// `None` means that the effective cell style has no data-style reference.
    /// A name shared by different families is reported as an ambiguity rather
    /// than being selected by an arbitrary precedence rule.
    pub fn effective_cell_data_style(
        &self,
        name: &str,
    ) -> FamilyResult<Option<DataStyleDefinition>> {
        let effective = self.effective_cell_style(name)?;
        let Some(data_style) = effective.data_style.as_deref() else {
            return Ok(None);
        };
        Ok(crate::advanced::resolve_effective_data_style(
            self.package.content_xml(),
            self.package.styles_xml(),
            data_style,
            self.limits.package_bytes,
        )
        .map(Some)?)
    }

    /// Resolve one source-qualified data-style definition.
    ///
    /// Common styles are available for inspection but remain read-only in
    /// ordinary edits.  The selector always includes owner and family so a
    /// reused ODF name cannot silently resolve to the wrong root.
    pub fn data_style(&self, selector: DataStyleSelector<'_>) -> FamilyResult<DataStyleDefinition> {
        Ok(crate::advanced::resolve_data_style(
            self.package.content_xml(),
            self.package.styles_xml(),
            selector,
            self.limits.package_bytes,
        )?)
    }

    /// Return the bounded source-qualified data-style catalog for one owner.
    pub fn data_styles(&self, owner: DataStyleOwner) -> FamilyResult<Vec<DataStyleDefinition>> {
        Ok(crate::advanced::data_style_catalog(
            self.package.content_xml(),
            self.package.styles_xml(),
            owner,
            self.limits.package_bytes,
        )?)
    }

    /// Report whether terminal password encryption can publish this exact snapshot.
    ///
    /// The report is machine-readable and accounts for encrypted input plus the caller's stale
    /// signature policy.
    ///
    /// # Errors
    ///
    /// Returns an error when the `encryption` feature is disabled or package
    /// security metadata is malformed.
    pub fn encryption_write_capability(
        &self,
        signatures: SignatureWritePolicy,
    ) -> FamilyResult<EncryptionWriteCapability> {
        let package = Arc::clone(&self.package);
        let reader = package.package().package()?;
        if reader.manifest().has_encrypted_entries() {
            return Ok(EncryptionWriteCapability::Refused(
                EncryptionWriteRefusal::EncryptedSourceRequiresCredentialSnapshot,
            ));
        }
        if (reader.has_file(DOCUMENT_SIGNATURE_PATH) || reader.has_file(MACRO_SIGNATURE_PATH))
            && matches!(signatures, SignatureWritePolicy::Refuse)
        {
            return Ok(EncryptionWriteCapability::Refused(
                EncryptionWriteRefusal::SignedSourceRequiresStripPolicy,
            ));
        }
        if !cfg!(feature = "encryption") {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "ODS encryption",
                "encrypting ODS packages requires the `encryption` feature",
            ));
        }
        Ok(EncryptionWriteCapability::Available)
    }

    /// Publish this exact plaintext snapshot as a bounded password-encrypted ODS archive.
    ///
    /// This terminal operation does not create an editable encrypted `Package`. Existing
    /// signatures are refused by default because encryption invalidates their package bytes.
    ///
    /// # Errors
    ///
    /// Returns an error for an empty/oversized password, encrypted or signed input, package
    /// bounds, or encrypted archive publication failure.
    pub fn encrypt_to_bytes(
        &self,
        password: &str,
        profile: EncryptionProfile,
    ) -> FamilyResult<Vec<u8>> {
        self.encrypt_to_bytes_with_signatures(password, profile, SignatureWritePolicy::Refuse)
    }

    /// Publish terminal encrypted bytes with an explicit stale-signature policy.
    ///
    /// `StripInvalidated` deliberately omits existing document and macro signature containers.
    ///
    /// # Errors
    ///
    /// Returns an error for an empty/oversized password, a machine-readable capability refusal,
    /// package bounds, or encrypted archive publication failure.
    pub fn encrypt_to_bytes_with_signatures(
        &self,
        password: &str,
        profile: EncryptionProfile,
        signatures: SignatureWritePolicy,
    ) -> FamilyResult<Vec<u8>> {
        if password.is_empty() || password.len() > 4_096 {
            return invalid("ODS encryption password must contain 1 through 4096 UTF-8 bytes")?;
        }
        match self.encryption_write_capability(signatures)? {
            EncryptionWriteCapability::Available => {},
            EncryptionWriteCapability::Refused(
                EncryptionWriteRefusal::EncryptedSourceRequiresCredentialSnapshot,
            ) => {
                return invalid(
                    "ODS terminal encryption refuses an already-encrypted source without a credential-retaining snapshot",
                )?;
            },
            EncryptionWriteCapability::Refused(
                EncryptionWriteRefusal::SignedSourceRequiresStripPolicy,
            ) => {
                return invalid(
                    "ODS terminal encryption requires explicit stale-signature stripping",
                )?;
            },
        }
        let package = Arc::clone(&self.package);
        let mut writer = PackageWriter::new_bounded(
            self.limits.package_bytes,
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer.set_mimetype(&package.package().mimetype()?)?;
        writer.set_encryption(password.to_string(), profile.shared())?;
        for path in ["content.xml", "styles.xml", "meta.xml"] {
            if package.package().has_file(path)? {
                let part = XmlSourcePart::load(package.package(), path)?;
                writer.add_spliced_xml(XmlSplicePublication::new(part))?;
            }
        }
        writer.copy_auxiliary_files_from(package.package())?;
        Ok(writer.finish_to_bounded_bytes()?)
    }

    /// Begin one clone-staged unified package transaction under the default
    /// bounds.
    ///
    /// # Errors
    ///
    /// Returns an error when the package exceeds the byte transaction bound
    /// or is encrypted (encrypted sources stay read-only exact no-ops). The
    /// resource-count bound is admitted by the first staging operation or
    /// commit, so constructing and dropping an edit remains O(1) in members.
    pub fn edit(&self) -> FamilyResult<Edit> {
        self.edit_with_options(EditOptions::new())
    }

    /// Begin one clone-staged unified package transaction under explicit
    /// bounds.
    ///
    /// # Errors
    ///
    /// As [`Self::edit`]; resource-count admission is deferred to the first
    /// staging operation or commit.
    pub fn edit_with_options(&self, options: EditOptions) -> FamilyResult<Edit> {
        Ok(self.edit_core(options.limits)?)
    }

    pub(crate) fn edit_core(&self, limits: Limits) -> CoreResult<Edit> {
        validate_package_size(self.source.len(), limits)?;
        if self
            .package
            .package()
            .package()?
            .manifest()
            .has_encrypted_entries()
        {
            return invalid(
                "ODS encrypted sources require an explicit credential-retaining transaction",
            );
        }
        let mut before = self.clone();
        before.limits = limits;
        if self.credentialed {
            before.package = Arc::new(self.package.clone_without_password()?);
            before.credentialed = false;
        }
        Ok(Edit {
            candidate: Arc::clone(&before.source),
            package: Arc::clone(&before.package),
            before,
            steps: Vec::new(),
            projection: Projection::default(),
            map_names: OnceLock::new(),
            added_rules: Vec::new(),
            same_assignments: false,
            spliced_parts: BTreeSet::new(),
        })
    }
}

/// One bounded inert auxiliary package resource.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Resource {
    path: String,
    media_type: String,
    bytes: Arc<[u8]>,
}

impl Resource {
    /// Construct one detached resource value.
    ///
    /// # Errors
    ///
    /// Returns an error for an unsafe/reserved path, empty media type, or noncompact XML payload.
    pub fn new(
        path: impl Into<String>,
        media_type: impl Into<String>,
        bytes: impl Into<Vec<u8>>,
    ) -> FamilyResult<Self> {
        let path = path.into();
        let media_type = media_type.into();
        validate_resource_path(&path)?;
        validate_media_type(&media_type)?;
        let bytes = bytes.into();
        validate_xml_resource(&media_type, &bytes)?;
        Ok(Self {
            path,
            media_type,
            bytes: Arc::from(bytes),
        })
    }

    /// Archive-relative resource path.
    #[must_use]
    pub fn path(&self) -> &str {
        &self.path
    }

    /// Declared manifest media type.
    #[must_use]
    pub fn media_type(&self) -> &str {
        &self.media_type
    }

    /// Exact inert resource bytes.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.bytes
    }
}

/// Explicit resource-collision policy for package and cross-document transfer.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Collision {
    /// Refuse any existing destination path.
    Reject,
    /// Reuse an existing byte-and-media equivalent resource, otherwise refuse.
    ReuseEquivalent,
    /// Explicitly replace an existing resource at the same safe path.
    Replace,
}

/// Outcome of one bounded resource transfer.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum TransferDisposition {
    /// New bytes were staged in the destination package.
    Added,
    /// Existing exactly equivalent bytes were reused.
    Reused,
    /// Existing bytes were explicitly replaced.
    Replaced,
}

/// Explicit disposition for signatures invalidated by a changed publication.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub enum SignatureWritePolicy {
    /// Reject changes to a signed source.
    #[default]
    Refuse,
    /// Deliberately omit stale document and macro signature containers.
    StripInvalidated,
}

/// Explicit encrypted-source write policy.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncryptionWritePolicy {
    /// Reject changes to encrypted source members; no password is inferred or retained.
    #[default]
    Refuse,
    /// Require password-backed decrypt/re-encrypt publication.
    ///
    /// The current unified ODS root exposes this intent explicitly but refuses it because it has
    /// no credential-bearing writer capability.
    DecryptAndReencrypt,
}

/// Bounded password-encryption profile for terminal ODS publication.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncryptionProfile {
    /// AES-256-CBC, SHA-256, and PBKDF2 for broad ODF compatibility.
    #[default]
    Compatible,
    /// AES-256-GCM, SHA-256, and Argon2id for authenticated encryption.
    Authenticated,
}

impl EncryptionProfile {
    fn shared(self) -> Profile {
        match self {
            Self::Compatible => Profile::compatible(),
            Self::Authenticated => Profile::authenticated(),
        }
    }
}

/// Machine-readable reason terminal password encryption cannot proceed.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncryptionWriteRefusal {
    /// The source already has encrypted members and requires a credential-retaining edit owner.
    EncryptedSourceRequiresCredentialSnapshot,
    /// Existing signatures require explicit stale-signature stripping.
    SignedSourceRequiresStripPolicy,
}

impl EncryptionWriteRefusal {
    /// The refusal class litchi-ops reports for this reason: the route cannot
    /// encrypt this source under the given policy.
    #[must_use]
    pub const fn kind(self) -> litchi_core::edit::RefusalKind {
        match self {
            Self::EncryptedSourceRequiresCredentialSnapshot => {
                litchi_core::edit::RefusalKind::UnsupportedOperation
            },
            Self::SignedSourceRequiresStripPolicy => litchi_core::edit::RefusalKind::Protected,
        }
    }
}

/// Availability of terminal password encryption for one exact snapshot and signature policy.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncryptionWriteCapability {
    Available,
    Refused(EncryptionWriteRefusal),
}

/// Caller-selected security disposition for changed package publication.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct SecurityWritePolicy {
    pub signatures: SignatureWritePolicy,
    pub encryption: EncryptionWritePolicy,
}

/// Explicit availability state for a cryptographic package operation.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum SecurityCapability {
    /// The operation is available under the documented bounded API.
    Available,
    /// The operation is irrelevant to the current source state.
    NotApplicable,
    /// The ODS unified root deliberately does not implement the operation.
    RefusedUnsupported,
    /// The operation would require caller credentials that this root never infers.
    RefusedCredentialsRequired,
}

/// Encrypt/sign/resign/decrypt/re-encrypt capability states for one exact snapshot.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SecurityCapabilities {
    pub encrypt: SecurityCapability,
    pub sign: SecurityCapability,
    pub resign: SecurityCapability,
    pub decrypt: SecurityCapability,
    pub reencrypt: SecurityCapability,
}

#[derive(Clone, Debug, PartialEq, Eq)]
struct Step {
    op: String,
    target: String,
    effects: Vec<String>,
}

/// A unified clone-staged ODS package edit.
#[derive(Clone, Debug)]
pub struct Edit {
    before: Package,
    candidate: Arc<Vec<u8>>,
    package: Arc<Archive>,
    steps: Vec<Step>,
    projection: Projection,
    map_names: OnceLock<bool>,
    // Staging step and first newly added position on its sheet.
    added_rules: Vec<(usize, usize)>,
    same_assignments: bool,
    spliced_parts: BTreeSet<String>,
}

/// Base style, cell and text properties, native attributes and number format
/// of a derived cell style.
pub type CellFormatRequest<'a> = (
    Option<&'a str>,
    &'a CellProperties,
    &'a TextProperties,
    &'a [(crate::advanced::CellAttribute, String)],
    Option<&'a str>,
);

impl Edit {
    /// Borrow the exact current package candidate.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        self.candidate.as_slice()
    }

    /// Stage worksheet structure, cell value, formula, and direct-style changes.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure or worksheet publication fails.
    pub fn worksheets<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::worksheet::Edit) -> CoreResult<()>,
    {
        let outcome: CoreResult<Option<(Arc<Archive>, Arc<Vec<u8>>, bool)>> = (|| {
            // The current candidate has already passed package validation at
            // the previous staging boundary.  Hand the immutable package
            // owner directly to the worksheet transaction; its semantic
            // snapshot still parses and validates the complete worksheet
            // graph, but does not rebuild the archive index.
            let snapshot = crate::worksheet::Snapshot::from_shared_package_with_xml_limits(
                Arc::clone(&self.package),
                self.before.xml_limits,
            )?;
            let mut edit = snapshot.edit();
            edit.keep_map_rows = self
                .before
                .workbook
                .get()
                .is_some_and(|w| w.layout_index().has_rules())
                || self
                    .steps
                    .iter()
                    .any(|s| s.op.starts_with("conditional-format."));
            edit.keep_map_rows = edit.keep_map_rows && self.maps_allowed();
            let mapped = edit.keep_map_rows;
            update(&mut edit)?;
            let writes = std::mem::take(&mut edit.writes);
            let commit = edit.commit()?;
            if !commit.changed() {
                return Ok(None);
            }
            let provenance_spliced = commit.content_provenance_spliced();
            let target = commit.into_snapshot();
            self.same_assignments = mapped
                && self.steps.is_empty()
                && conditional::same_assignments(snapshot.sheets(), target.sheets());
            let package = target.package_owner();
            if let Some(result) = self.input_results(&package, target.sheets(), &writes)? {
                let bytes = result.shared_bytes_owner();
                return Ok(Some((Arc::new(result), bytes, provenance_spliced)));
            }
            Ok(Some((
                package,
                target.into_shared_bytes(),
                provenance_spliced,
            )))
        })();
        let Some((package, candidate, provenance_spliced)) = outcome? else {
            return Ok(());
        };
        if provenance_spliced {
            self.stage_package_family("worksheet.edit", "worksheets", package, candidate, true)
                .map(|_| ())
        } else {
            self.stage_package_family("worksheet.edit", "worksheets", package, candidate, false)
                .map(|_| ())
        }
    }

    /// Stage ordered named-range and named-expression changes.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure or definition publication fails.
    pub fn definitions<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::definitions::Edit) -> CoreResult<()>,
    {
        let snapshot = crate::definitions::Snapshot::from_bytes_with_xml_limits(
            self.candidate.as_ref().clone(),
            self.before.xml_limits,
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        self.stage_spliced_family(
            "definition.edit",
            "definitions",
            commit.snapshot().as_bytes().to_vec(),
        )
    }

    /// Stage cell-annotation CRUD.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, annotation publication, or package rebuild fails.
    pub fn annotations<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::annotations::Edit) -> CoreResult<()>,
    {
        let package = Arc::clone(&self.package);
        let snapshot = crate::annotations::Snapshot::parse(
            package.content_xml(),
            &package.xml_limits_value(),
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        if commit.changed()
            && let Some(edit) = commit.splice(package.content_xml().len())
        {
            let bytes = crate::advanced::sheet_features::splice_sheet(
                &self.candidate,
                vec![edit],
                self.before.limits.package_bytes,
            )?;
            return self.stage_spliced_family("annotation.edit", "annotations", bytes);
        }
        let bytes = if commit.changed() {
            package
                .replace_content_xml(commit.content_xml())?
                .into_bytes()
        } else {
            self.candidate.as_ref().clone()
        };
        self.stage_family("annotation.edit", "annotations", bytes)
            .map(|_| ())
    }

    /// Stage bounded content-validation definition CRUD.
    ///
    /// Cell bindings remain compact source-owned runs. Removal and clear operations are refused
    /// while any such run retains a definition, and renames are refused because this API does not
    /// perform an atomic binding rewrite. Changed publication is security-checked only by
    /// [`Self::commit`] or [`Self::commit_with_security`].
    ///
    /// # Errors
    ///
    /// Returns an error for opaque ownership, broken binding closure, limits, allocation,
    /// provenance-splice failure, or typed package readback failure.
    pub fn content_validations<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(
            &mut crate::content_validation::Edit<'_, '_>,
        ) -> crate::content_validation::Result<()>,
    {
        let source = std::mem::replace(&mut self.candidate, Arc::new(Vec::new()));
        let outcome: CoreResult<Option<(Arc<Archive>, Arc<Vec<u8>>)>> = (|| {
            let package = Arc::clone(&self.package);
            let snapshot = crate::content_validation::Snapshot::parse(package.content_xml())
                .map_err(content_validation_error)?;
            let mut edit = snapshot.edit().map_err(content_validation_error)?;
            update(&mut edit).map_err(content_validation_error)?;
            let commit = edit.commit().map_err(content_validation_error)?;
            if !commit.changed() {
                return Ok(None);
            }
            let target = crate::content_validation::publish_package_commit(&package, &commit)?;
            let bytes = target.shared_bytes_owner();
            Ok(Some((Arc::new(target), bytes)))
        })();
        self.candidate = source;
        let Some((package, candidate)) = outcome? else {
            return Ok(());
        };
        self.stage_package_family(
            "content-validation.edit",
            "content-validations",
            package,
            candidate,
            true,
        )
        .map(|_| ())
    }

    /// Replace the document properties `meta.xml` projects
    /// ([`litchi_core::Metadata`]): title, subject, description, keywords,
    /// author, last author, creation and modification times, language and
    /// revision. Every other `meta.xml` element and attribute is retained
    /// byte-for-byte; a change to a field `meta.xml` cannot store is refused
    /// before staging. An equal projection stages nothing.
    ///
    /// # Errors
    ///
    /// Returns an error when the metadata change is unsupported or the
    /// patched `meta.xml` fails validation or the package bound.
    pub fn set_metadata(&mut self, metadata: &litchi_core::Metadata) -> FamilyResult<()> {
        let package = Arc::clone(&self.package);
        let snapshot = package.metadata_snapshot()?;
        let mut transaction = snapshot.transaction();
        transaction.replace(metadata.clone())?;
        let commit = transaction.commit()?;
        if !commit.changed() {
            return Ok(());
        }
        let xml = commit
            .into_owned_xml()
            .ok_or_else(|| invalid_error("changed ODS metadata transaction produced no XML"))?;
        let bytes = package.replace_metadata_xml(Some(&xml))?.into_bytes();
        self.stage_family("metadata.edit", "metadata", bytes)
            .map(|_| ())
    }

    /// Stage inert RDF graph and triple CRUD.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure or RDF package publication fails.
    pub fn rdf<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::metadata_graphs::Edit) -> CoreResult<()>,
    {
        let snapshot = crate::metadata_graphs::Snapshot::from_bytes_with_xml_limits(
            self.candidate.as_ref().clone(),
            self.before.xml_limits,
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit();
        self.stage_family(
            "rdf.edit",
            "metadata-graphs",
            commit.snapshot().as_bytes().to_vec(),
        )
        .map(|_| ())
    }

    /// Stage document, sheet, and direct cell-style protection metadata.
    ///
    /// This does not grant an unlock capability. A changed transaction whose accepted source is
    /// already protected is refused at the unified commit boundary.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, protection publication, or package rebuild fails.
    pub fn protection<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::protection::Edit) -> CoreResult<()>,
    {
        let package = Arc::clone(&self.package);
        let snapshot = crate::protection::Snapshot::parse(
            package.content_xml(),
            package.styles_xml(),
            &package.xml_limits_value(),
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        let bytes = if commit.changed() {
            package
                .replace_content_xml(commit.content_xml())?
                .into_bytes()
        } else {
            self.candidate.as_ref().clone()
        };
        self.stage_family("protection.edit", "protection", bytes)
            .map(|_| ())
    }

    /// Stage `DataPilot` table CRUD.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure or `DataPilot` package publication fails.
    pub fn data_pilot<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::data_pilot::Edit) -> CoreResult<()>,
    {
        let snapshot = crate::data_pilot::Snapshot::from_bytes_with_xml_limits(
            self.candidate.as_ref().clone(),
            self.before.xml_limits,
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        self.stage_family(
            "data-pilot.edit",
            "data-pilot",
            commit.snapshot().as_bytes().to_vec(),
        )
        .map(|_| ())
    }

    /// Stage inert database-range CRUD (`table:database-ranges`).
    ///
    /// No database, query, refresh or filter executes.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure or database-range package
    /// publication fails.
    pub fn database_ranges<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::database_range::Edit) -> CoreResult<()>,
    {
        let snapshot = crate::database_range::Snapshot::from_bytes_with_xml_limits(
            self.candidate.as_ref().clone(),
            self.before.xml_limits,
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        self.stage_family(
            "database-range.edit",
            "database-ranges",
            commit.snapshot().as_bytes().to_vec(),
        )
        .map(|_| ())
    }

    /// Stage scenario declaration CRUD (`table:scenario`). Scenario values
    /// are never applied.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, scenario validation or the
    /// `content.xml` publication fails.
    pub fn scenarios<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::scenario::Edit) -> CoreResult<()>,
    {
        let package = Arc::clone(&self.package);
        let snapshot =
            crate::scenario::Snapshot::parse(package.content_xml()).map_err(|error| {
                CoreError::InvalidFormat(format!(
                    "ODS scenario metadata inspection failed: {error}"
                ))
            })?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        if !commit.changed() {
            return Ok(());
        }
        let bytes = package
            .replace_content_xml(commit.snapshot().source_xml())?
            .into_bytes();
        self.stage_family("scenario.edit", "scenarios", bytes)
            .map(|_| ())
    }

    /// Stage table-template CRUD in `styles.xml`.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, template validation or the
    /// `styles.xml` publication fails.
    pub fn table_templates<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::styles::table_template::Edit) -> CoreResult<()>,
    {
        let package = Arc::clone(&self.package);
        let snapshot = crate::styles::table_template::Snapshot::from_source(package.styles_xml())?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit()?;
        if !commit.changed() {
            return Ok(());
        }
        let bytes = package
            .replace_styles_xml(commit.snapshot().source_xml())?
            .into_bytes();
        self.stage_family("table-template.edit", "table-templates", bytes)
            .map(|_| ())
    }

    /// Stage inert DDE link and sheet-source CRUD. Sources are never
    /// refreshed.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, DDE validation or the
    /// `content.xml` publication fails.
    pub fn dde<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::dde::Edit) -> CoreResult<()>,
    {
        let context = crate::dde::default_context();
        let package = Arc::clone(&self.package);
        let snapshot = crate::dde::Snapshot::parse_with_context(
            package.content_xml(),
            crate::dde::Limits::default(),
            &context,
        )
        .map_err(CoreError::from)?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit(&context)?;
        if !commit.changed() {
            return Ok(());
        }
        let bytes = package
            .replace_content_xml(commit.snapshot().source_xml())?
            .into_bytes();
        self.stage_family("dde.edit", "dde", bytes).map(|_| ())
    }

    /// Stage consolidation, label-range, cell range-source and detective
    /// metadata CRUD.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, metadata validation or the
    /// `content.xml` publication fails.
    pub fn sheet_metadata<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::sheet_metadata::Edit) -> CoreResult<()>,
    {
        let context = crate::sheet_metadata::default_context();
        let package = Arc::clone(&self.package);
        let snapshot = crate::sheet_metadata::Snapshot::parse_with_context(
            package.content_xml(),
            crate::sheet_metadata::Limits::default(),
            &context,
        )?;
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        let commit = edit.commit(&context)?;
        if !commit.changed() {
            return Ok(());
        }
        let bytes = package
            .replace_content_xml(commit.snapshot().source_xml())?
            .into_bytes();
        self.stage_family("sheet-metadata.edit", "sheet-metadata", bytes)
            .map(|_| ())
    }

    /// Replace (`Some`) or remove (`None`) the calculation settings
    /// (`table:calculation-settings`).
    ///
    /// # Errors
    ///
    /// Returns an error when the settings are invalid or the `content.xml`
    /// publication fails.
    pub fn set_settings(
        &mut self,
        settings: Option<&crate::settings::Settings>,
    ) -> FamilyResult<()> {
        if let Some(settings) = settings {
            settings.validate()?;
        }
        let bytes = self
            .package
            .replace_calculation_settings(settings)?
            .into_bytes();
        self.stage_family("settings.set", "settings", bytes)
            .map(|_| ())
    }

    /// Stage tracked-change graph CRUD and acceptance metadata.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, tracked-change publication, or package rebuild fails.
    pub fn tracked_changes<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::tracked_changes::Edit) -> CoreResult<()>,
    {
        let package = Arc::clone(&self.package);
        let snapshot = crate::tracked_changes::Snapshot::parse(package.content_xml())?;
        let mut edit = crate::tracked_changes::Edit::new(snapshot)?;
        update(&mut edit)?;
        let commit = edit.commit()?;
        let bytes = if commit.changed() {
            package
                .replace_content_xml(commit.content_xml())?
                .into_bytes()
        } else {
            self.candidate.as_ref().clone()
        };
        self.stage_family("tracked-change.edit", "tracked-changes", bytes)
            .map(|_| ())
    }

    /// Stage embedded-chart part replacement.
    ///
    /// # Errors
    ///
    /// Returns an error when the closure, compact chart XML, or chart publication is invalid.
    pub fn charts<F>(&mut self, update: F) -> FamilyResult<()>
    where
        F: FnOnce(&mut crate::charts::Edit) -> CoreResult<()>,
    {
        let snapshot = crate::charts::Snapshot::from_bytes_with_xml_limits(
            self.candidate.as_ref().clone(),
            crate::charts::Limits::default(),
            self.before.xml_limits,
        )?;
        let before = snapshot.charts().to_vec();
        let mut edit = snapshot.edit();
        update(&mut edit)?;
        for (index, chart) in edit.charts().iter().enumerate() {
            if before.get(index) != Some(chart) {
                litchi_odf_common::compact_xml::validate(
                    chart.content_xml().as_bytes(),
                    litchi_odf_common::compact_xml::Limits::default(),
                )
                .map_err(CoreError::from)?;
            }
        }
        let commit = edit.commit()?;
        self.stage_family(
            "chart.edit",
            "charts",
            commit.snapshot().as_bytes().to_vec(),
        )
        .map(|_| ())
    }

    /// Replace one existing non-repeated cell body with checked rich paragraphs and inline runs.
    ///
    /// The splice is provenance-bound to the exact `content.xml`; untouched producer formatting
    /// stays byte-exact while the replacement cell is compact authored XML.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing/repeated cell, invalid rich text, unsafe hyperlink, package
    /// bound, compactness failure, or complete readback failure.
    pub fn set_rich_cell_text(
        &mut self,
        sheet: &str,
        row: usize,
        column: usize,
        rich: &RichText,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::set_rich_text(
            &self.candidate,
            sheet,
            row,
            column,
            rich,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("cell.rich-text", &format!("{sheet}!R{row}C{column}"), bytes)
    }

    /// Set one inert formula through a fine-grained provenance splice.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing/repeated cell, invalid formula, package bound, compactness,
    /// or complete readback failure.
    pub fn set_cell_formula(
        &mut self,
        sheet: &str,
        row: usize,
        column: usize,
        formula: &str,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::set_cell_formula(
            &self.candidate,
            sheet,
            row,
            column,
            formula,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("cell.formula", &format!("{sheet}!R{row}C{column}"), bytes)
    }

    /// Set a direct cell style reference through a fine-grained provenance splice.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing/repeated cell, invalid style name, package bound,
    /// compactness, or complete readback failure.
    pub fn set_cell_style(
        &mut self,
        sheet: &str,
        row: usize,
        column: usize,
        style_name: &str,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::set_cell_style(
            &self.candidate,
            sheet,
            row,
            column,
            style_name,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("cell.style", &format!("{sheet}!R{row}C{column}"), bytes)
    }

    /// Change the style of a rectangular run without rewriting cell bodies.
    /// Returns false if the XML needs the general worksheet editor.
    ///
    /// # Errors
    /// Returns an error for invalid coordinates, unknown styles or a failed splice.
    pub fn try_style_cells(
        &mut self,
        sheet: &str,
        rect: crate::advanced::sheet_features::Rect,
        style: &str,
    ) -> FamilyResult<bool> {
        let (r, c, y, x) = rect;
        if r > y || c > x || y >= 1_048_576 || x >= 16384 {
            return Err(CoreError::InvalidFormat("invalid ODS cell range".into()).into());
        }
        crate::advanced::CellFormats::read(
            self.package.content_xml(),
            self.package.styles_xml(),
            self.before.xml_limits,
        )?
        .checked_lineage(style)?;
        let Some(bytes) = crate::advanced::sheet_features::style_cells(
            &self.candidate,
            sheet,
            rect,
            style,
            self.before.limits.package_bytes,
        )?
        else {
            return Ok(false);
        };
        self.stage_spliced_family("cell.style", sheet, bytes)?;
        Ok(true)
    }

    /// Append one compact row without rewriting existing Calc XML.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, invalid row, package bound, or splice failure.
    pub fn append_row(&mut self, sheet: &str, row: &crate::Row) -> FamilyResult<()> {
        let bytes = crate::advanced::append_row(
            &self.candidate,
            sheet,
            row,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("row.insert", sheet, bytes)
    }

    /// Remove one checked physical non-repeated row.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, out-of-range/repeated row, or splice failure.
    pub fn remove_row(&mut self, sheet: &str, physical_position: usize) -> FamilyResult<()> {
        let bytes = crate::advanced::remove_row(
            &self.candidate,
            sheet,
            physical_position,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("row.remove", &format!("{sheet}#{physical_position}"), bytes)
    }

    /// Atomically insert, remove, or move logical rows in a worksheet.
    ///
    /// Operations are interpreted in order against the result of the preceding
    /// operation. Repeated physical row runs are split and compacted without
    /// logical expansion. Supported formulas, ranges, drawing anchors and
    /// cell notes follow the edit. Inserting blank rows inside a merge
    /// extends it. Removing a covered row shortens it. Unmerge the cells
    /// before removing the first row of a multi-row merge.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or ambiguous sheet, invalid sequential
    /// coordinates, an unsafe dependency owner, unsupported source structure,
    /// logical/physical/output bounds, or provenance publication failure. The
    /// edit remains unchanged after every refusal.
    pub fn edit_logical_rows(
        &mut self,
        sheet: &str,
        edits: &[LogicalRowOperation],
    ) -> FamilyResult<()> {
        if edits.is_empty() {
            return Ok(());
        }
        let insertions = edits
            .iter()
            .filter(|e| matches!(e, LogicalRowOperation::Insert { .. }))
            .count();
        let bytes = crate::advanced::edit_logical_rows(
            &self.rule_source(
                sheet,
                u32::try_from(insertions)
                    .ok()
                    .filter(|&n| n != 0)
                    .map(crate::advanced::sheet_features::maps::Insert::Rows),
            )?,
            sheet,
            edits,
            self.before.limits.package_bytes,
        )?;
        self.stage_structure("row.logical-batch", sheet, bytes)
    }

    /// Append one compact structural column declaration.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, invalid column, package bound, or splice failure.
    pub fn append_column(
        &mut self,
        sheet: &str,
        column: &crate::model::structure::Column,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::append_column(
            &self.candidate,
            sheet,
            column,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("column.insert", sheet, bytes)
    }

    /// Remove one checked physical non-repeated column declaration.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, out-of-range/repeated column, or splice failure.
    pub fn remove_column(&mut self, sheet: &str, physical_position: usize) -> FamilyResult<()> {
        let bytes = crate::advanced::remove_column(
            &self.candidate,
            sheet,
            physical_position,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family(
            "column.remove",
            &format!("{sheet}#{physical_position}"),
            bytes,
        )
    }

    /// Append one checked compact worksheet.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid sheet, package bound, or provenance splice failure.
    pub fn append_sheet(&mut self, sheet: &crate::Sheet) -> FamilyResult<()> {
        let bytes = crate::advanced::append_sheet(
            &self.candidate,
            sheet,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family(
            "sheet.insert",
            &sheet.name,
            self.sheet_results(bytes, None)?,
        )
    }

    /// Remove one worksheet by exact name.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing/ambiguous sheet or provenance splice failure.
    pub fn remove_sheet(&mut self, sheet: &str) -> FamilyResult<()> {
        self.remove_sheet_beside(sheet, &[])
    }

    /// Remove one worksheet of a flat document's projection, which does not
    /// show the charts on the other sheets. Each chart is its place and its
    /// content, see [`crate::flat::Workbook::charts_beside`].
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::remove_sheet`], also if one of these
    /// charts still refers to the sheet.
    pub fn remove_sheet_beside(
        &mut self,
        sheet: &str,
        charts: &[(String, String)],
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::remove_sheet(
            &self.candidate,
            sheet,
            charts,
            self.before.limits.package_bytes,
        )?;
        self.stage_structure(
            "sheet.remove",
            sheet,
            self.sheet_results(bytes, Some(sheet))?,
        )
    }

    /// Move one complete, dependency-free worksheet to a checked final position.
    ///
    /// The selected worksheet's exact XML fragment travels as one owner. This
    /// deliberately refuses formulas, named/database/validation/print ranges,
    /// settings, scripts, tracked changes, embedded objects, protection, MCE,
    /// foreign namespaces, and other sheet-order/name dependencies rather than
    /// leaving an ordinal or name binding stale. Unselected package members and
    /// XML outside the table-owner span remain source exact.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or duplicate selector, invalid position,
    /// unsupported dependency owner, source/output bound, or provenance splice
    /// failure. Every refusal leaves the edit unchanged.
    pub fn move_sheet(&mut self, sheet: &str, position: SheetPosition) -> FamilyResult<()> {
        let package = Arc::clone(&self.package);
        let count = crate::Workbook::from_shared_package(package, self.before.xml_limits)?
            .sheets()
            .len();
        if count == 0 {
            return invalid_family("ODS sheet move requires a non-empty workbook");
        }
        let final_position = match position {
            SheetPosition::First => 0,
            SheetPosition::Last => count - 1,
            SheetPosition::Index(index) if index < count => index,
            SheetPosition::Index(index) => {
                return invalid_family(format!(
                    "ODS sheet move destination {index} exceeds sheet count {count}"
                ));
            },
        };
        let bytes = crate::advanced::move_sheet(
            &self.candidate,
            sheet,
            final_position,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("sheet.move", sheet, self.sheet_results(bytes, None)?)
    }

    /// Copy one complete, dependency-free worksheet to a checked final position and name.
    ///
    /// The source worksheet's exact table fragment is cloned within the same document. Only the
    /// cloned `table:name` value is authored. Same-document style references, including a style
    /// that hides a sheet, remain valid; formulas, ranges, validation bindings, drawings, forms,
    /// scripts/events, protection, tracked changes, external links, IDs, MCE, unknown markup,
    /// signatures, encryption, and ambiguous names are refused before staging.
    ///
    /// `SheetPosition::Index(index)` names the copied sheet's final zero-based insertion slot and
    /// may equal the source sheet count to append.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or duplicate selector, invalid/colliding destination name,
    /// invalid position, unsupported dependency owner, finite work/output bound, or provenance
    /// splice failure. Every refusal leaves the edit unchanged.
    pub fn copy_sheet(
        &mut self,
        source_sheet: &str,
        destination_name: &str,
        position: SheetPosition,
    ) -> FamilyResult<()> {
        let package = Arc::clone(&self.package);
        let count = crate::Workbook::from_shared_package(package, self.before.xml_limits)?
            .sheets()
            .len();
        if count == 0 {
            return invalid_family("ODS sheet copy requires a non-empty workbook");
        }
        let final_position = match position {
            SheetPosition::First => 0,
            SheetPosition::Last => count,
            SheetPosition::Index(index) if index <= count => index,
            SheetPosition::Index(index) => {
                return invalid_family(format!(
                    "ODS sheet copy destination {index} exceeds final sheet count {}",
                    count + 1
                ));
            },
        };
        let bytes = crate::advanced::copy_sheet(
            &self.candidate,
            source_sheet,
            destination_name,
            Some(final_position),
            self.before.limits.package_bytes,
        )?;
        let source_id = DiagnosticFingerprint::of(source_sheet.as_bytes()).as_hex();
        let destination_id = DiagnosticFingerprint::of(destination_name.as_bytes()).as_hex();
        self.stage_structure(
            "sheet.copy",
            &format!("sha256:{source_id}->sha256:{destination_id}@{final_position}"),
            self.sheet_results(bytes, None)?,
        )
    }

    /// Transfer one bounded plain-scalar worksheet from another immutable ODS snapshot.
    ///
    /// The source closure accepts only scalar/string/boolean/number/date/time cells, bounded
    /// repeated rows/cells, and direct plain text paragraphs. Formulas, styles, ranges, merges,
    /// validations, drawings, charts, images, scripts/events, external references, unknown XML,
    /// encryption, signatures, protection, and ambiguous destination names are refused before
    /// the destination candidate is staged. The source table fragment is copied lexically apart
    /// from its destination `table:name`; the source snapshot is never changed.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or ambiguous source selector, invalid/colliding destination
    /// name, invalid position, unsupported dependency owner, namespace collision, finite work or
    /// output bound, or provenance splice failure. Every refusal leaves this edit unchanged.
    pub fn transfer_plain_scalar_sheet_from(
        &mut self,
        source: &Package,
        source_sheet: &str,
        destination_name: &str,
        position: SheetPosition,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::transfer_plain_scalar_sheet(
            &self.candidate,
            source.as_bytes(),
            source_sheet,
            destination_name,
            position,
            self.before.limits.package_bytes,
        )?;
        let source_id = source.fingerprint().as_hex();
        let source_sheet_id = DiagnosticFingerprint::of(source_sheet.as_bytes()).as_hex();
        let destination_id = DiagnosticFingerprint::of(destination_name.as_bytes()).as_hex();
        let position_id = match position {
            SheetPosition::First => "first".to_string(),
            SheetPosition::Last => "last".to_string(),
            SheetPosition::Index(index) => format!("index:{index}"),
        };
        self.stage_spliced_family(
            "sheet.transfer",
            &format!(
                "source:{source_id}/sheet:{source_sheet_id}->sha256:{destination_id}@{position_id}"
            ),
            self.sheet_results(bytes, None)?,
        )
    }

    /// Return the name of an automatic cell style with the requested
    /// properties, inserting it only if no matching definition exists.
    /// Other cells keep their original style.
    ///
    /// # Errors
    /// Refuses an unmodeled base style, invalid formatting or a failed splice.
    pub fn ensure_cell_format(
        &mut self,
        base: Option<&str>,
        cell: &CellProperties,
        text: &TextProperties,
    ) -> FamilyResult<String> {
        self.ensure_cell_format_with(base, cell, text, &[], None)
    }

    /// Add a display format to an ODF date or clock with no existing data style.
    /// Leave producer styles that cannot be reproduced intact.
    ///
    /// # Errors
    /// Returns an error for malformed styles or an unsafe style splice.
    #[doc(hidden)]
    pub fn ensure_date_format(
        &mut self,
        base: Option<&str>,
        code: &str,
    ) -> FamilyResult<Option<String>> {
        if let Some(name) = base {
            let xml = self.package.content_xml();
            let formats = crate::advanced::CellFormats::read(
                xml,
                self.package.styles_xml(),
                self.before.xml_limits,
            )?;
            if !formats.accepts_date_format(xml, name)? {
                return Ok(None);
            }
        }
        self.ensure_cell_format_with(
            base,
            &Default::default(),
            &Default::default(),
            &[],
            Some(code),
        )
        .map(Some)
    }

    /// Derive an automatic style with additional native ODF attribute values.
    ///
    /// # Errors
    /// Refuses invalid attributes, an unmodeled base or an unsafe style splice.
    pub fn ensure_cell_format_with(
        &mut self,
        base: Option<&str>,
        cell: &CellProperties,
        text: &TextProperties,
        attrs: &[(crate::advanced::CellAttribute, String)],
        number_format: Option<&str>,
    ) -> FamilyResult<String> {
        self.ensure_cell_formats(&[(base, cell, text, attrs, number_format)])
            .map(|mut names| names.remove(0))
    }

    /// Derive one automatic style per request and store them in one step.
    /// Each request holds the base style, the cell and text properties,
    /// native attribute values and a number format.
    ///
    /// # Errors
    /// Refuses invalid attributes, an unmodeled base or an unsafe style splice.
    pub fn ensure_cell_formats(
        &mut self,
        requests: &[CellFormatRequest<'_>],
    ) -> FamilyResult<Vec<String>> {
        let xml = self.package.content_xml();
        let mut formats = crate::advanced::CellFormats::read(
            xml,
            self.package.styles_xml(),
            self.before.xml_limits,
        )?;
        if requests.iter().any(|request| {
            request
                .0
                .and_then(|name| formats.resolve(name))
                .is_some_and(|style| style.has_maps())
        }) && !self.maps_allowed()
        {
            formats.keep_producer_maps();
        }
        let mut names = Vec::with_capacity(requests.len());
        let mut added = Vec::new();
        let mut styles = String::new();
        for &(base, cell, text, attrs, number_format) in requests {
            let (name, markup) = formats.derive(xml, base, cell, text, attrs, number_format)?;
            if let Some(markup) = markup {
                styles.push_str(&markup);
                added.push(name.clone());
            }
            names.push(name);
        }
        if let Some(first) = added.first() {
            let bytes = crate::advanced::insert_automatic_styles(
                &self.candidate,
                &styles,
                &added,
                self.before.limits.package_bytes,
            )?;
            self.stage_spliced_family("style.put", first, bytes)?;
        }
        Ok(names)
    }

    /// Add one compact automatic table-cell style to `content.xml`.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid/duplicate style, color, package bound, or splice failure.
    pub fn put_cell_style(&mut self, style: &CellStyle) -> FamilyResult<()> {
        let bytes = crate::advanced::put_cell_style(
            &self.candidate,
            style,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("style.put", &style.name, bytes)
    }

    /// Add a dependency-checked automatic number/text/cell style graph.
    ///
    /// # Errors
    ///
    /// Returns an error for duplicate names, unresolved parent/data-style references, invalid
    /// properties, existing-name collisions, bounds, or splice failure.
    pub fn put_style_graph(&mut self, graph: &StyleGraph) -> FamilyResult<()> {
        let bytes = crate::advanced::put_style_graph(
            &self.candidate,
            graph,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("style-graph.put", "automatic-styles", bytes)
    }

    /// Replace every same-family automatic style named by a closed graph.
    ///
    /// Unrelated automatic styles and formatting outside checked splice ranges remain exact.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid graph, absent/duplicate/mismatched nodes, bounds, or splice
    /// failure.
    pub fn replace_style_graph(&mut self, graph: &StyleGraph) -> FamilyResult<()> {
        let bytes = crate::advanced::replace_style_graph(
            &self.candidate,
            graph,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("style-graph.replace", "automatic-styles", bytes)
    }

    /// Add a dependency-checked graph containing the extended ODF number and
    /// data-style vocabulary.  Definitions are authored in the mutable
    /// `content.xml` automatic-style owner; common `styles.xml` definitions
    /// remain read-only.
    pub fn put_extended_style_graph(&mut self, graph: &StyleGraphExtension) -> FamilyResult<()> {
        let bytes = crate::advanced::put_extended_style_graph(
            &self.candidate,
            graph,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("extended-style-graph.put", "automatic-styles", bytes)
    }

    /// Replace the source-qualified automatic data-style definitions in a
    /// complete graph.  The selector identifies one graph node and every
    /// additional node is applied atomically in the same owner.
    ///
    /// The selected source body must be semantically compatible with the
    /// replacement family.  Unsupported source markup is preserved for reads
    /// but refused for canonical replacement.
    pub fn replace_extended_style_graph(
        &mut self,
        selector: DataStyleSelector<'_>,
        graph: &StyleGraphExtension,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::replace_extended_style_graph(
            &self.candidate,
            selector,
            graph,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("extended-style-graph.replace", selector.name, bytes)
    }

    /// Patch only common metadata attributes on one source-qualified
    /// automatic data-style definition.  The selected body and every opaque
    /// child remain source exact.
    pub fn patch_data_style(
        &mut self,
        selector: DataStyleSelector<'_>,
        patch: &DataStyleAttributePatch,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::patch_data_style(
            &self.candidate,
            selector,
            patch,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("data-style.patch", selector.name, bytes)
    }

    /// Remove exact automatic-style names when no retained XML node references them.
    ///
    /// # Errors
    ///
    /// Returns an error for duplicates, absent styles, retained references, bounds, or splice
    /// failure.
    pub fn remove_automatic_styles(&mut self, names: &[String]) -> FamilyResult<()> {
        let bytes = crate::advanced::remove_automatic_styles(
            &self.candidate,
            names,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("style-graph.remove", "automatic-styles", bytes)
    }

    /// Atomically add a style dependency graph and apply rich text to one cell.
    ///
    /// # Errors
    ///
    /// Returns an error when either the graph or rich cell publication fails; no partial style
    /// nodes are retained.
    pub fn set_rich_cell_text_with_styles(
        &mut self,
        sheet: &str,
        row: usize,
        column: usize,
        rich: &RichText,
        styles: &StyleGraph,
    ) -> FamilyResult<()> {
        let declared = styles
            .text_styles
            .iter()
            .map(|style| style.name.as_str())
            .collect::<BTreeSet<_>>();
        if rich.paragraphs().iter().flatten().any(|run| {
            matches!(
                run,
                RichRun::Span { style_name, .. } if !declared.contains(style_name.as_str())
            )
        }) {
            return invalid_family("ODS rich cell style dependency is unresolved");
        }
        let mut candidate = self.clone();
        candidate.put_style_graph(styles)?;
        candidate.set_rich_cell_text(sheet, row, column, rich)?;
        *self = candidate;
        Ok(())
    }

    /// Replace or remove the typed conditional-format catalog of one sheet.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid rules/ranges, an unknown sheet, bounds, or splice failure.
    pub fn set_conditional_formats(
        &mut self,
        sheet: &str,
        formats: &[crate::model::conditional_format::Format],
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::set_conditional_formats(
            &self.candidate,
            sheet,
            formats,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("conditional-format.edit", sheet, bytes)
    }

    /// Add one conditional format to a sheet; the formatting it applies becomes
    /// a named cell style in `styles.xml`. Returns its position among the
    /// sheet's conditional formats.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, an invalid rule, bounds, or
    /// splice failure.
    pub fn add_sheet_format(
        &mut self,
        sheet: &str,
        format: &crate::model::conditional_format::Format,
        style: &crate::advanced::sheet_features::FormatStyle,
    ) -> FamilyResult<usize> {
        self.add_sheet_formats(sheet, std::slice::from_ref(format), style)
    }

    /// Replace the conditional format at `index` of a sheet.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing format, an invalid rule, bounds, or
    /// splice failure.
    pub fn set_sheet_format(
        &mut self,
        sheet: &str,
        index: usize,
        format: &crate::model::conditional_format::Format,
        style: &crate::advanced::sheet_features::FormatStyle,
    ) -> FamilyResult<()> {
        let mut notice = Projection {
            skipped: !self.maps_allowed(),
            ..Default::default()
        };
        let bytes = crate::advanced::sheet_features::set_format(
            &self.rule_source(sheet, None)?,
            sheet,
            index,
            format,
            style,
            self.before.limits.package_bytes,
            &mut notice,
        )?;
        self.stage_feature("conditional-format.set", sheet, bytes)?;
        self.projection.merge(notice);
        Ok(())
    }

    /// Remove the conditional format at `index` of a sheet.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing format, bounds, or splice failure.
    pub fn remove_sheet_format(&mut self, sheet: &str, index: usize) -> FamilyResult<()> {
        let mut notice = Projection {
            skipped: !self.maps_allowed(),
            ..Default::default()
        };
        let bytes = crate::advanced::sheet_features::remove_format(
            &self.rule_source(sheet, None)?,
            sheet,
            index,
            self.before.limits.package_bytes,
            &mut notice,
        )?;
        self.stage_feature("conditional-format.remove", sheet, bytes)?;
        self.projection.merge(notice);
        Ok(())
    }

    /// Add one content validation bound to cells of a sheet; returns its
    /// position among the sheet's validations.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, cells outside the written
    /// grid, bounds, or splice failure.
    pub fn add_sheet_validation(
        &mut self,
        sheet: &str,
        spec: &crate::advanced::sheet_features::ValidationSpec,
    ) -> FamilyResult<usize> {
        let (bytes, position) = crate::advanced::sheet_features::add_validation(
            &self.candidate,
            sheet,
            spec,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("content-validation.add", sheet, bytes)?;
        Ok(position)
    }

    /// Replace the validation at `index` of a sheet.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing validation, one another sheet binds,
    /// bounds, or splice failure.
    pub fn set_sheet_validation(
        &mut self,
        sheet: &str,
        index: usize,
        spec: &crate::advanced::sheet_features::ValidationSpec,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::sheet_features::set_validation(
            &self.candidate,
            sheet,
            index,
            spec,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("content-validation.set", sheet, bytes)
    }

    /// Remove the validation at `index` of a sheet: its bindings, and its
    /// definition when no other sheet binds it.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing validation, bounds, or splice failure.
    pub fn remove_sheet_validation(&mut self, sheet: &str, index: usize) -> FamilyResult<()> {
        let bytes = crate::advanced::sheet_features::remove_validation(
            &self.candidate,
            sheet,
            index,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("content-validation.remove", sheet, bytes)
    }

    /// Set (or, with `None`, remove) the auto-filter database range of a
    /// sheet, a zero-based inclusive `(first_row, first_column, last_row,
    /// last_column)` rectangle.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown sheet, an ambiguous filter, bounds,
    /// or splice failure.
    pub fn set_sheet_auto_filter(
        &mut self,
        sheet: &str,
        range: Option<(u32, u32, u32, u32)>,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::sheet_features::set_auto_filter(
            &self.candidate,
            sheet,
            range,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("database-range.auto-filter", sheet, bytes)
    }

    /// Apply layout changes to a worksheet, row or column.
    ///
    /// # Errors
    /// Returns an error for an invalid style, missing sheet or failed splice.
    pub fn set_layout(
        &mut self,
        sheet: &str,
        target: crate::advanced::sheet_features::layout::Target,
        layout: &crate::advanced::sheet_features::layout::Layout,
    ) -> FamilyResult<()> {
        if let Some(name) = layout.default_style.as_deref().filter(|s| !s.is_empty()) {
            crate::advanced::CellFormats::read(
                self.package.content_xml(),
                self.package.styles_xml(),
                self.before.xml_limits,
            )?
            .checked_lineage(name)?;
        }
        let bytes = crate::advanced::sheet_features::layout::set(
            &self.candidate,
            sheet,
            target,
            layout,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("sheet.layout", sheet, bytes)
    }

    /// Update a sheet in the first Calc view.
    ///
    /// # Errors
    /// Returns an error for an invalid view or failed publication.
    pub fn set_sheet_view(
        &mut self,
        sheet: &str,
        view: &crate::advanced::sheet_features::ViewChange,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::sheet_features::view::set(
            &self.candidate,
            sheet,
            view,
            self.before.limits.package_bytes,
        )?;
        if self.stage("sheet.view", sheet, bytes)? {
            self.spliced_parts.insert("settings.xml".to_owned());
        }
        Ok(())
    }

    /// Replace the manual page breaks of a sheet's rows (`rows`) or columns:
    /// the zero-based indexes a break precedes.
    ///
    /// # Errors
    ///
    /// Returns an error for an index outside the sheet's written grid,
    /// bounds, or splice failure.
    pub fn set_sheet_breaks(
        &mut self,
        sheet: &str,
        rows: bool,
        breaks: &[u32],
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::sheet_features::set_breaks(
            &self.candidate,
            sheet,
            rows,
            breaks,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("page-break.set", sheet, bytes)
    }

    /// Add a cell-anchored custom shape, or a picture frame whose image is
    /// `resource`, to a sheet; returns its position among the sheet's drawings
    /// of its kind.
    ///
    /// # Errors
    ///
    /// Returns an error for a used name, invalid geometry, a resource that
    /// differs from the frame's image path, a collision, bounds, or splice
    /// failure.
    pub fn add_sheet_drawing(
        &mut self,
        sheet: &str,
        spec: &crate::advanced::sheet_features::DrawingSpec,
        resource: Option<(Resource, Collision)>,
    ) -> FamilyResult<usize> {
        self.add_sheet_drawing_at(sheet, spec, resource, &Default::default())
    }

    /// Change the frame, end cell, name or alternative text of the drawing
    /// at `index` among a sheet's drawings of `kind`.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing drawing, invalid geometry, a used
    /// name, bounds, or splice failure.
    pub fn set_sheet_drawing(
        &mut self,
        sheet: &str,
        kind: crate::advanced::sheet_features::DrawingKind,
        index: usize,
        change: &crate::advanced::sheet_features::DrawingChange,
    ) -> FamilyResult<()> {
        if change.end_cell.is_some() && !self.package.standard_drawing_prefixes() {
            return Err(crate::advanced::sheet_features::drawing::unsupported_prefixes().into());
        }
        let bytes = crate::advanced::sheet_features::set_drawing(
            &self.candidate,
            sheet,
            (kind, index),
            change,
            &Default::default(),
            self.package.standard_drawing_prefixes(),
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing.set", sheet, bytes)
    }

    /// Remove the drawing at `index` among a sheet's drawings of `kind`, and
    /// a picture's image when nothing else references it.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing drawing, bounds, or splice failure.
    pub fn remove_sheet_drawing(
        &mut self,
        sheet: &str,
        kind: crate::advanced::sheet_features::DrawingKind,
        index: usize,
    ) -> FamilyResult<()> {
        let (bytes, images, standard) = crate::advanced::sheet_features::remove_drawing(
            &self.candidate,
            sheet,
            kind,
            index,
            self.package.standard_drawing_prefixes(),
            self.before.limits.package_bytes,
        )?;
        if !standard {
            let mut candidate = self.clone();
            candidate.stage_spliced("drawing.remove", sheet, bytes)?;
            if let Some(path) = images.first()
                && !path.contains("://")
                && candidate.package.package().has_file(path)?
                && refuse_referenced_removal(&candidate.package, path).is_ok()
            {
                candidate.remove_resource(path)?;
            }
            *self = candidate;
            return Ok(());
        }
        let bytes = litchi_odf_common::package::edit::prune_pictures(bytes, &images)?;
        self.stage_structure("drawing.remove", sheet, bytes)
    }

    /// Replace or remove the typed sparkline-group catalog of one sheet.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid groups/ranges, an unknown sheet, bounds, or splice failure.
    pub fn set_sparkline_groups(
        &mut self,
        sheet: &str,
        groups: &[crate::model::sparkline::Group],
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::set_sparkline_groups(
            &self.candidate,
            sheet,
            groups,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("sparkline.edit", sheet, bytes)
    }

    /// Replace or remove the inert spreadsheet form-button catalog.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid controls, duplicate containers, bounds, or splice failure.
    pub fn set_form_controls(&mut self, controls: &[FormControl]) -> FamilyResult<()> {
        let bytes = crate::advanced::set_forms(
            &self.candidate,
            controls,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("form.edit", "forms", bytes)
    }

    /// Replace bound form controls and close every declared image dependency atomically.
    ///
    /// # Errors
    ///
    /// Returns an error for duplicate controls, invalid bindings, an absent/unprovided image,
    /// collision, bounds, or splice failure.
    pub fn set_bound_form_controls_with_resources(
        &mut self,
        controls: &[BoundFormControl],
        resources: Vec<Resource>,
        collision: Collision,
    ) -> FamilyResult<()> {
        let mut candidate = self.clone();
        let supplied = resources
            .iter()
            .map(Resource::path)
            .collect::<BTreeSet<_>>();
        let current = Arc::clone(&candidate.package);
        for control in controls {
            if let Some(path) = &control.image_path
                && !supplied.contains(path.as_str())
                && !current.package().has_file(path)?
            {
                return invalid_family(format!("ODS form image dependency '{path}' is unresolved"));
            }
        }
        for resource in resources {
            let _disposition = candidate.put_resource(resource, collision)?;
        }
        let bytes = crate::advanced::set_bound_forms(
            &candidate.candidate,
            controls,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("form.bindings", "forms", bytes)?;
        *self = candidate;
        Ok(())
    }

    /// Replace typed inert controls, event bindings, and image dependencies atomically.
    ///
    /// Events and macro targets are retained as data and are never executed.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid controls/events/bindings, unresolved images, collisions,
    /// bounds, or splice failure.
    pub fn set_rich_form_controls_with_resources(
        &mut self,
        controls: &[RichFormControl],
        resources: Vec<Resource>,
        collision: Collision,
    ) -> FamilyResult<()> {
        let mut candidate = self.clone();
        let supplied = resources
            .iter()
            .map(Resource::path)
            .collect::<BTreeSet<_>>();
        let current = Arc::clone(&candidate.package);
        for control in controls {
            if let Some(path) = &control.image_path
                && !supplied.contains(path.as_str())
                && !current.package().has_file(path)?
            {
                return invalid_family(format!("ODS form image dependency '{path}' is unresolved"));
            }
        }
        for resource in resources {
            let _disposition = candidate.put_resource(resource, collision)?;
        }
        let bytes = crate::advanced::set_rich_forms(
            &candidate.candidate,
            controls,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("form.rich", "forms", bytes)?;
        *self = candidate;
        Ok(())
    }

    /// Atomically add a drawing frame and its exact package dependency.
    ///
    /// The detached resource path must equal the drawing reference. Both staged changes roll back
    /// if either collision policy or XML publication fails.
    ///
    /// # Errors
    ///
    /// Returns an error for dependency mismatch, collision, invalid drawing, bounds, or splice
    /// failure.
    pub fn put_drawing_with_resource(
        &mut self,
        sheet: &str,
        drawing: &Drawing,
        resource: Resource,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        if drawing.resource_path != resource.path {
            return invalid_family("ODS drawing dependency path differs from its resource");
        }
        let mut candidate = self.clone();
        let disposition = candidate.put_resource(resource, collision)?;
        let bytes = crate::advanced::put_drawing(
            &candidate.candidate,
            sheet,
            drawing,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("drawing.put", &drawing.name, bytes)?;
        *self = candidate;
        Ok(disposition)
    }

    /// Atomically add a positioned drawing frame and its package dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid geometry/anchor, dependency mismatch, collision, bounds, or
    /// splice failure.
    pub fn put_drawing_frame_with_resource(
        &mut self,
        sheet: &str,
        frame: &DrawingFrame,
        resource: Resource,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        if frame.resource_path != resource.path {
            return invalid_family("ODS drawing-frame dependency path differs from its resource");
        }
        let mut candidate = self.clone();
        let disposition = candidate.put_resource(resource, collision)?;
        let bytes = crate::advanced::put_drawing_frame(
            &candidate.candidate,
            sheet,
            frame,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("drawing-frame.put", &frame.name, bytes)?;
        *self = candidate;
        Ok(disposition)
    }

    /// Add a bounded drawing group containing rich text frames.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid identity, duplicate names, geometry, rich text, bounds, or
    /// splice failure.
    pub fn put_drawing_group(&mut self, sheet: &str, group: &DrawingGroup) -> FamilyResult<()> {
        let bytes = crate::advanced::put_drawing_group(
            &self.candidate,
            sheet,
            group,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing-group.put", &group.name, bytes)
    }

    /// Add a finite positioned rectangle, ellipse, or line with optional rich text.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid identity, duplicate names, geometry, rich text, bounds, or
    /// splice failure.
    pub fn put_drawing_geometry(
        &mut self,
        sheet: &str,
        geometry: &DrawingGeometry,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::put_drawing_geometry(
            &self.candidate,
            sheet,
            geometry,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing-geometry.put", &geometry.name, bytes)
    }

    /// Add a bounded positioned polygon or polyline with optional rich text.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid identity, view-box coordinates, geometry, rich text, bounds,
    /// duplicate names, or splice failure.
    pub fn put_drawing_polygon(
        &mut self,
        sheet: &str,
        polygon: &DrawingPolygon,
    ) -> FamilyResult<()> {
        let bytes = crate::advanced::put_drawing_polygon(
            &self.candidate,
            sheet,
            polygon,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing-polygon.put", &polygon.name, bytes)
    }

    /// Atomically add a package-backed chart drawing and compact chart content dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for an unsafe object path, noncompact/malformed chart XML, collision,
    /// bounds, drawing publication, or full chart readback failure.
    pub fn put_chart_object(
        &mut self,
        sheet: &str,
        chart: &ChartObject,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        let content_path = format!("{}/content.xml", chart.object_path);
        let resource = Resource::new(&content_path, "text/xml", chart.content_xml.as_bytes())?;
        let mut candidate = self.clone();
        let disposition = candidate.put_resource(resource, collision)?;
        let package = Arc::clone(&candidate.package);
        candidate.candidate = Arc::new(rebuild_package(
            package.package(),
            package.content_xml(),
            Vec::new(),
            vec![(
                format!("{}/", chart.object_path),
                litchi_odf_common::constants::ODF_CHART.to_string(),
            )],
            Vec::<String>::new(),
            Vec::<String>::new(),
        )?);
        let bytes = crate::advanced::put_chart_object(
            &candidate.candidate,
            sheet,
            chart,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("chart-object.put", &chart.name, bytes)?;
        let chart_snapshot = crate::charts::Snapshot::from_bytes_with_xml_limits(
            candidate.candidate.as_ref().clone(),
            crate::charts::Limits::default(),
            candidate.before.xml_limits,
        )?;
        if chart_snapshot
            .charts()
            .iter()
            .all(|value| value.name() != Some(chart.name.as_str()))
        {
            return invalid_family("ODS chart dependency failed typed readback");
        }
        *self = candidate;
        Ok(disposition)
    }

    /// Serialize a typed chart definition and add its complete package-backed occurrence.
    ///
    /// # Errors
    ///
    /// Returns an error when chart serialization, compactness, collision, dependency publication,
    /// or typed readback fails.
    pub fn put_chart_definition(
        &mut self,
        sheet: &str,
        drawing_name: &str,
        object_path: &str,
        definition: &crate::charts::Definition,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        let part = crate::charts::Part::from_definition(definition)?;
        self.put_chart_object(
            sheet,
            &ChartObject {
                name: drawing_name.to_string(),
                object_path: object_path.to_string(),
                content_xml: part.xml().to_string(),
            },
            collision,
        )
    }

    /// Transfer one compact package-backed chart and every member below its object root.
    ///
    /// Relative chart data references remain valid because dependency paths below the source root
    /// are reproduced below the destination root. The transfer is clone-staged and atomic.
    ///
    /// # Errors
    ///
    /// Returns an error for an absent content part, unsafe roots, noncompact XML dependencies,
    /// collision, bounds, drawing publication, or typed chart readback failure.
    pub fn transfer_chart_dependencies(
        &mut self,
        source: &Package,
        source_object_path: &str,
        sheet: &str,
        drawing_name: &str,
        destination_object_path: &str,
        collision: Collision,
    ) -> FamilyResult<Vec<TransferDisposition>> {
        let source_content_path = format!("{source_object_path}/content.xml");
        let destination_content_path = format!("{destination_object_path}/content.xml");
        validate_resource_path(&source_content_path)?;
        validate_resource_path(&destination_content_path)?;
        let source_package = Arc::clone(&source.package);
        let content = source_package
            .package()
            .has_file(&source_content_path)?
            .then(|| source_package.package().get_file(&source_content_path))
            .transpose()?
            .ok_or_else(|| invalid_error("ODS chart source content.xml was not found"))?;
        let content_xml = String::from_utf8(content)
            .map_err(|_error| invalid_error("ODS chart source content.xml is not UTF-8"))?;
        let source_prefix = format!("{source_object_path}/");
        let destination_prefix = format!("{destination_object_path}/");
        let manifest = source_package.package().package()?;
        let mut candidate = self.clone();
        let mut dispositions = Vec::new();
        for path in source_package.package().files()? {
            let Some(relative) = path.strip_prefix(&source_prefix) else {
                continue;
            };
            if relative.is_empty() || relative == "content.xml" || path.ends_with('/') {
                continue;
            }
            let destination = format!("{destination_prefix}{relative}");
            let media_type = manifest
                .manifest()
                .get_media_type(&path)
                .unwrap_or("application/octet-stream");
            let resource = Resource::new(
                destination,
                media_type,
                source_package.package().get_file(&path)?,
            )?;
            dispositions.push(candidate.put_resource(resource, collision)?);
        }
        dispositions.push(candidate.put_chart_object(
            sheet,
            &ChartObject {
                name: drawing_name.to_string(),
                object_path: destination_object_path.to_string(),
                content_xml,
            },
            collision,
        )?);
        *self = candidate;
        Ok(dispositions)
    }

    /// Transfer one resource dependency and author a destination drawing reference atomically.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing source, unsafe destination, collision, bounds, or splice
    /// failure.
    pub fn transfer_drawing(
        &mut self,
        source: &Package,
        source_path: &str,
        sheet: &str,
        drawing_name: &str,
        destination_path: &str,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        let source_resource = source.resource(source_path)?.ok_or_else(|| {
            invalid_error(format!(
                "ODS drawing resource '{source_path}' was not found"
            ))
        })?;
        let resource = Resource::new(
            destination_path,
            source_resource.media_type,
            source_resource.bytes.as_ref().to_vec(),
        )?;
        self.put_drawing_with_resource(
            sheet,
            &Drawing {
                name: drawing_name.to_string(),
                resource_path: destination_path.to_string(),
            },
            resource,
            collision,
        )
    }

    /// Atomically remove a drawing reference and its now-unreferenced resource dependency.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing drawing/resource, retained reference, bounds, or splice
    /// failure.
    pub fn remove_drawing_with_resource(
        &mut self,
        sheet: &str,
        drawing_name: &str,
        resource_path: &str,
    ) -> FamilyResult<()> {
        let mut candidate = self.clone();
        let bytes = crate::advanced::remove_drawing(
            &candidate.candidate,
            sheet,
            drawing_name,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("drawing.remove", drawing_name, bytes)?;
        candidate.remove_resource(resource_path)?;
        *self = candidate;
        Ok(())
    }

    /// Add, reuse, or explicitly replace one bounded auxiliary resource.
    ///
    /// # Errors
    ///
    /// Returns an error for a collision, unsafe path, oversized resource, noncompact XML, signed,
    /// encrypted, malformed, or over-budget package candidate.
    pub fn put_resource(
        &mut self,
        resource: Resource,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        validate_resource_size(resource.bytes.len(), self.before.limits)?;
        let package = Arc::clone(&self.package);
        let existing = package.package().has_file(&resource.path)?;
        if existing {
            let bytes = package.package().get_file(&resource.path)?;
            let reader = package.package().package()?;
            let media_type = reader
                .manifest()
                .get_media_type(&resource.path)
                .unwrap_or("application/octet-stream");
            let equivalent =
                bytes.as_slice() == resource.as_bytes() && media_type == resource.media_type();
            match collision {
                Collision::Reject => {
                    return invalid_family("ODS resource destination already exists");
                },
                Collision::ReuseEquivalent if equivalent => {
                    return Ok(TransferDisposition::Reused);
                },
                Collision::ReuseEquivalent => {
                    return invalid_family("ODS resource destination is not equivalent");
                },
                Collision::Replace if equivalent => return Ok(TransferDisposition::Reused),
                Collision::Replace => {},
            }
        }
        let bytes = replace_resource(
            &package,
            Some(&resource),
            &resource.path,
            self.before.limits,
        )?;
        self.stage_family("resource.put", &resource.path, bytes)?;
        Ok(if existing {
            TransferDisposition::Replaced
        } else {
            TransferDisposition::Added
        })
    }

    /// Copy one bounded inert resource from another immutable ODS snapshot.
    ///
    /// # Errors
    ///
    /// Returns an error when the source resource is absent or either source/destination constraint
    /// rejects the transfer.
    pub fn transfer_resource(
        &mut self,
        source: &Package,
        source_path: &str,
        destination_path: &str,
        collision: Collision,
    ) -> FamilyResult<TransferDisposition> {
        let source_resource = source.resource(source_path)?.ok_or_else(|| {
            CoreError::InvalidFormat(format!(
                "ODS transfer resource '{source_path}' was not found"
            ))
        })?;
        let resource = Resource::new(
            destination_path,
            source_resource.media_type,
            source_resource.bytes.as_ref().to_vec(),
        )?;
        self.put_resource(resource, collision)
    }

    /// Remove one unreferenced auxiliary resource.
    ///
    /// # Errors
    ///
    /// Returns an error when the path is absent, referenced by retained XML, reserved, or package
    /// rebuilding fails.
    pub fn remove_resource(&mut self, path: &str) -> FamilyResult<()> {
        validate_resource_path(path)?;
        let package = Arc::clone(&self.package);
        if !package.package().has_file(path)? {
            return invalid_family(format!("ODS resource '{path}' was not found"));
        }
        refuse_referenced_removal(&package, path)?;
        let bytes = replace_resource(&package, None, path, self.before.limits)?;
        self.stage_family("resource.remove", path, bytes)
            .map(|_| ())
    }

    /// Validate security policy, reopen the complete candidate, and publish one durable patch.
    ///
    /// Exact no-ops retain the source allocation and remain permitted for signed, encrypted, or
    /// protected input. Sheet protection without a key can be cleared
    /// separately if the workbook structure is unprotected.
    ///
    /// # Errors
    ///
    /// Returns an error for a security refusal, bound failure, malformed candidate, typed readback
    /// failure, noncompact authored XML, or durable-patch construction failure.
    pub fn commit(self) -> FamilyResult<Commit> {
        self.commit_with_security(SecurityWritePolicy::default())
    }

    /// This edit with the named definitions behind the tables and rows, where
    /// the schema wants them. Excel calls a workbook corrupt that has them
    /// first. `None` when they stand there already, when they cannot be moved
    /// or when nothing is staged.
    #[must_use]
    pub fn with_ordered_definitions(&self) -> Option<Self> {
        use crate::codec::names::{order, splice};
        let xml = self.package.content_xml();
        if self.steps.is_empty()
            || self.candidate.as_slice() == self.before.as_bytes()
            || !order::has_early(xml)
        {
            return None;
        }
        let moves = order::repair(xml).ok().filter(|moves| !moves.is_empty())?;
        let bytes = splice::publish(&self.package, &moves).ok()?.into_bytes();
        let mut ordered = self.clone();
        ordered
            .stage_spliced("definition.edit", "definitions", bytes)
            .ok()?;
        Some(ordered)
    }

    /// Validate and publish under an explicit signature/encryption write policy.
    ///
    /// # Errors
    ///
    /// Returns an error when the selected policy refuses signed, encrypted, or protected input,
    /// or when bounds, compactness, readback, or durable patch construction fails.
    pub fn commit_with_security(self, policy: SecurityWritePolicy) -> FamilyResult<Commit> {
        Ok(self.commit_core(policy)?)
    }

    pub(crate) fn commit_core(mut self, policy: SecurityWritePolicy) -> CoreResult<Commit> {
        // Resource admission belongs to the first operation on an edit, not
        // to edit construction.  This also covers an untouched edit whose
        // first operation is commit, before a no-op snapshot is published.
        self.ensure_resource_limit()?;
        if self.candidate.as_slice() == self.before.as_bytes() || self.steps.is_empty() {
            let source: Arc<[u8]> = Arc::from(self.before.source.as_slice());
            let patch = Patch::build(Arc::clone(&source), source, Vec::new(), self.before.limits)?;
            return Ok(Commit {
                snapshot: self.before,
                patch,
                displaced: String::new(),
                diagnostics: Diagnostics::unchanged(self.steps.len()),
            });
        }
        self.project_rules()?;
        let operation_count = self.steps.len();
        let content_provenance_spliced = self.spliced_parts.contains("content.xml");
        enforce_security_policy(&self.before, policy, &self.steps, &self.candidate)?;
        validate_package_size(self.candidate.len(), self.before.limits)?;
        validate_authored_parts(&self.before.source, &self.candidate, &self.spliced_parts)?;
        // `self.package` was validated when the latest candidate was staged.
        // Re-run the complete facade readback against that same immutable
        // package owner instead of rebuilding its archive/index from bytes.
        let snapshot = Package::from_shared_package(
            Arc::clone(&self.package),
            self.before.limits,
            self.before.xml_limits,
        )?;
        let source: Arc<[u8]> = Arc::from(self.before.source.as_slice());
        let target: Arc<[u8]> = Arc::from(snapshot.source.as_slice());
        let patch = Patch::build(source, target, self.steps, snapshot.limits)?;
        Ok(Commit {
            snapshot,
            patch,
            diagnostics: Diagnostics::for_changed_commit(
                operation_count,
                content_provenance_spliced,
                self.projection.skipped || !self.projection.displaced.is_empty(),
            ),
            displaced: self.projection.displaced,
        })
    }

    fn stage(&mut self, op: &str, target: &str, candidate: Vec<u8>) -> CoreResult<bool> {
        self.stage_shared(op, target, Arc::new(candidate))
    }

    fn stage_family(&mut self, op: &str, target: &str, candidate: Vec<u8>) -> FamilyResult<bool> {
        Ok(self.stage(op, target, candidate)?)
    }

    fn stage_shared(
        &mut self,
        op: &str,
        target: &str,
        candidate: Arc<Vec<u8>>,
    ) -> CoreResult<bool> {
        validate_package_size(candidate.len(), self.before.limits)?;
        self.ensure_resource_limit()?;
        let effects = changed_effects(&self.candidate, candidate.as_slice())?;
        if effects.is_empty() {
            return Ok(false);
        }
        for effect in &effects {
            if let Some(path) = effect.strip_prefix("part:") {
                self.spliced_parts.remove(path);
            }
        }
        let validated = Archive::from_shared_bytes_with_xml_limits(
            Arc::clone(&candidate),
            self.before.xml_limits,
        )?;
        validate_resource_count(&validated, self.before.limits)?;
        self.candidate = Arc::clone(&candidate);
        self.package = Arc::new(validated);
        self.steps.push(Step {
            op: op.to_string(),
            target: target.to_string(),
            effects,
        });
        Ok(true)
    }

    fn stage_package(
        &mut self,
        op: &str,
        target: &str,
        package: Arc<Archive>,
        candidate: Arc<Vec<u8>>,
        provenance_spliced: bool,
    ) -> CoreResult<bool> {
        validate_package_size(candidate.len(), self.before.limits)?;
        self.ensure_resource_limit()?;
        let effects = changed_effects(&self.candidate, candidate.as_slice())?;
        if effects.is_empty() {
            return Ok(false);
        }
        validate_resource_count(&package, self.before.limits)?;
        for effect in &effects {
            if let Some(path) = effect.strip_prefix("part:") {
                self.spliced_parts.remove(path);
            }
        }
        // The worksheet owner has already validated this exact package and
        // completed its typed graph readback.  Keep the same immutable package
        // handle for the unified commit boundary; the final facade reopen is
        // still performed by `Package::from_package`.
        self.candidate = candidate;
        self.package = package;
        self.steps.push(Step {
            op: op.to_string(),
            target: target.to_string(),
            effects,
        });
        if provenance_spliced {
            self.spliced_parts.insert("content.xml".to_string());
        }
        Ok(true)
    }

    fn ensure_resource_limit(&self) -> CoreResult<()> {
        validate_resource_count(&self.package, self.before.limits)
    }

    fn stage_package_family(
        &mut self,
        op: &str,
        target: &str,
        package: Arc<Archive>,
        candidate: Arc<Vec<u8>>,
        provenance_spliced: bool,
    ) -> FamilyResult<bool> {
        Ok(self.stage_package(op, target, package, candidate, provenance_spliced)?)
    }

    fn stage_spliced(&mut self, op: &str, target: &str, candidate: Vec<u8>) -> CoreResult<()> {
        if self.stage(op, target, candidate)? {
            self.spliced_parts.insert("content.xml".to_string());
        }
        Ok(())
    }

    fn stage_spliced_family(
        &mut self,
        op: &str,
        target: &str,
        candidate: Vec<u8>,
    ) -> FamilyResult<()> {
        Ok(self.stage_spliced(op, target, candidate)?)
    }

    /// Stage a candidate whose `content.xml` and `styles.xml` changes are
    /// provenance splices.
    fn stage_feature(&mut self, op: &str, target: &str, candidate: Vec<u8>) -> CoreResult<()> {
        if self.stage(op, target, candidate)? {
            self.spliced_parts.insert("content.xml".to_string());
            self.spliced_parts.insert("styles.xml".to_string());
        }
        Ok(())
    }
}

/// A durable, exact-source, reversible unified package patch.
#[derive(Clone)]
pub struct Patch {
    source: Arc<[u8]>,
    target: Arc<[u8]>,
    semantic: CorePatch<Reversible>,
    steps: Vec<Step>,
    limits: Limits,
}

impl fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("source", &self.source.len())
            .field("target", &self.target.len())
            .field("semantic", &self.semantic)
            .field("steps", &self.steps)
            .field("limits", &self.limits)
            .finish()
    }
}

impl Patch {
    fn build(
        source: Arc<[u8]>,
        target: Arc<[u8]>,
        mut steps: Vec<Step>,
        limits: Limits,
    ) -> CoreResult<Self> {
        if steps.is_empty() {
            if source != target {
                return invalid("ODS package changed without a semantic owner operation");
            }
            let mut blobs = BlobBundle::new(limits.patch.blobs());
            let _source_id = blobs
                .insert_shared(Arc::clone(&source))
                .map_err(patch_error)?;
            let semantic = CorePatch::<Reversible>::new(
                limits.patch,
                FORMAT,
                Vec::<ReversibleOperation>::new(),
                blobs.clone(),
                blobs,
            )
            .map_err(patch_error)?;
            return Ok(Self {
                source,
                target,
                semantic,
                steps,
                limits,
            });
        }
        let actual_effects = changed_effects(&source, &target)?
            .into_iter()
            .collect::<BTreeSet<_>>();
        for step in &mut steps {
            step.effects
                .retain(|effect| actual_effects.contains(effect));
        }
        steps.retain(|step| !step.effects.is_empty());
        if source != target && steps.is_empty() {
            return invalid("ODS package changed without a semantic owner operation");
        }
        let mut forward_blobs = BlobBundle::new(limits.patch.blobs());
        let mut reverse_blobs = BlobBundle::new(limits.patch.blobs());
        let target_id = forward_blobs
            .insert_shared(Arc::clone(&target))
            .map_err(patch_error)?;
        let source_id = reverse_blobs
            .insert_shared(Arc::clone(&source))
            .map_err(patch_error)?;
        let source_hash = source_id.as_hex();
        let target_hash = target_id.as_hex();
        let mut operations = Vec::new();
        operations
            .try_reserve_exact(steps.len())
            .map_err(|_allocation_error| invalid_error("ODS patch operation allocation failed"))?;
        for step in &steps {
            let forward =
                semantic_operation(limits.patch, step, &source_hash, &target_hash, "forward")?;
            let inverse =
                semantic_operation(limits.patch, step, &target_hash, &source_hash, "inverse")?;
            operations.push(ReversibleOperation::new(forward, inverse));
        }
        let semantic = CorePatch::<Reversible>::new(
            limits.patch,
            FORMAT,
            operations,
            forward_blobs,
            reverse_blobs,
        )
        .map_err(patch_error)?;
        Ok(Self {
            source,
            target,
            semantic,
            steps,
            limits,
        })
    }

    /// Whether applying this patch preserves the exact package bytes.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        !self.changed()
    }

    /// Whether this patch changes exact package bytes.
    #[must_use]
    pub(crate) fn changed(&self) -> bool {
        self.source != self.target
    }

    /// Semantic operations in deterministic transaction order.
    #[must_use]
    pub fn operations(&self) -> &[PatchOperation] {
        self.semantic.operations()
    }

    /// Check exact source applicability.
    #[must_use]
    pub fn is_applicable_to(&self, snapshot: &Package) -> bool {
        self.source.as_ref() == snapshot.as_bytes()
    }

    /// Serialize the bounded semantic envelope as canonical deterministic JSON.
    ///
    /// # Errors
    ///
    /// Returns an error when the configured output bound is exceeded.
    pub fn to_deterministic_json(&self) -> FamilyResult<Vec<u8>> {
        Ok(self.semantic.to_deterministic_json().map_err(patch_error)?)
    }

    /// Parse a canonical deterministic semantic envelope with explicit ODS limits.
    ///
    /// # Errors
    ///
    /// Returns an error for noncanonical/untrusted JSON, wrong format vocabulary, malformed
    /// operations or blobs, package-bound failures, or mismatched fingerprints.
    pub fn from_deterministic_json(bytes: &[u8], limits: Limits) -> FamilyResult<Self> {
        let semantic = CorePatch::<Reversible>::from_deterministic_json(bytes, limits.patch)
            .map_err(patch_error)?;
        Ok(Self::from_semantic(semantic, limits)?)
    }

    /// Apply under an explicit signature/encryption write policy.
    ///
    /// # Errors
    ///
    /// Returns an error for stale lineage, a security-policy refusal, bounds, malformed target,
    /// or complete facade readback failure.
    pub(crate) fn apply_with_security(
        &self,
        snapshot: &Package,
        policy: SecurityWritePolicy,
    ) -> CoreResult<Commit> {
        if !self.is_applicable_to(snapshot) {
            return invalid("ODS unified patch source snapshot does not match");
        }
        // Patch replay is another first operation boundary for an owner that
        // may have been opened before resource admission.  Refuse an
        // over-limit source before constructing or retaining the target
        // snapshot.
        validate_resource_count(&snapshot.package, self.limits)?;
        if self.changed() {
            enforce_security_policy(snapshot, policy, &self.steps, &self.target)?;
        }
        let target = Package::from_vec_with(
            self.target.as_ref().to_vec(),
            self.limits,
            snapshot.xml_limits,
        )?;
        validate_resource_count(&target.package, self.limits)?;
        Ok(Commit {
            snapshot: target,
            patch: self.clone(),
            displaced: String::new(),
            diagnostics: Diagnostics::patch_replay(self.changed()),
        })
    }

    /// Return the durable semantic patch restoring the exact accepted source.
    #[must_use]
    pub fn inverse(&self) -> Self {
        let semantic = self.semantic.inverse();
        let mut steps = self.steps.clone();
        steps.reverse();
        Self {
            source: self.target.clone(),
            target: self.source.clone(),
            semantic,
            steps,
            limits: self.limits,
        }
    }

    /// Deterministically join two provably disjoint patches from one exact source.
    ///
    /// # Errors
    ///
    /// Returns a structured lineage, limit, semantic-overlap, or physical-overlap refusal.
    pub fn join(&self, other: &Self) -> Result<Self, JoinError> {
        if self.limits != other.limits {
            return Err(JoinError {
                failure: JoinFailure::DifferentLimits,
                detail: "ODS semantic patches use different finite bounds".to_string(),
            });
        }
        let mut joined = JoinedSubEdits::new(self.source.clone(), self.limits.composition);
        joined
            .join(self.as_sub_edit().map_err(JoinError::candidate)?)
            .map_err(JoinError::from_core)?;
        joined
            .join(other.as_sub_edit().map_err(JoinError::candidate)?)
            .map_err(JoinError::from_core)?;
        joined_patch(joined, self.limits).map_err(JoinError::candidate)
    }

    /// Build a non-applying deterministic three-way plan from two branches.
    ///
    /// # Errors
    ///
    /// Returns an error when lineage, limits, or finite planning bounds differ.
    pub fn three_way(left: &Self, right: &Self) -> FamilyResult<ThreeWayPlan> {
        if left.limits != right.limits {
            return invalid_family("ODS three-way branches use different finite bounds");
        }
        let mut left_branch = JoinedSubEdits::new(left.source.clone(), left.limits.composition);
        left_branch
            .join(left.as_sub_edit()?)
            .map_err(|error| composition_error(error.failure()))?;
        let mut right_branch = JoinedSubEdits::new(right.source.clone(), right.limits.composition);
        right_branch
            .join(right.as_sub_edit()?)
            .map_err(|error| composition_error(error.failure()))?;
        let plan = ThreeWayMergePlan::new(left_branch, right_branch).map_err(|error| {
            invalid_error(format!(
                "ODS three-way planning failed: {:?}",
                error.failure()
            ))
        })?;
        Ok(ThreeWayPlan {
            plan: Some(plan),
            limits: left.limits,
        })
    }

    fn as_sub_edit(&self) -> CoreResult<SubEdit<Arc<[u8]>, Branch>> {
        let id = self
            .semantic
            .fingerprint()
            .unwrap_or_else(|_error| DiagnosticFingerprint::of(&self.target))
            .as_hex();
        SubEdit::new(
            self.source.clone(),
            self.limits.composition,
            id,
            Vec::new(),
            patch_effects(&self.steps),
            Branch {
                target: self.target.clone(),
                steps: self.steps.clone(),
            },
        )
        .map_err(|error| invalid_error(format!("ODS composition sub-edit failed: {error}")))
    }

    fn from_semantic(semantic: CorePatch<Reversible>, limits: Limits) -> CoreResult<Self> {
        if semantic.format() != FORMAT {
            return invalid("durable patch does not use the ODS document vocabulary");
        }
        let inverse = semantic.inverse();
        let target = only_blob(semantic.blobs())?;
        let source = only_blob(inverse.blobs())?;
        validate_package_size(source.len(), limits)?;
        validate_package_size(target.len(), limits)?;
        let source_hash = DiagnosticFingerprint::of(&source).as_hex();
        let target_hash = DiagnosticFingerprint::of(&target).as_hex();
        let (forward_direction, inverse_direction) =
            match semantic.operations().first().and_then(operation_direction) {
                Some("forward") | None => ("forward", "inverse"),
                Some("inverse") => ("inverse", "forward"),
                Some(_) => return invalid("ODS durable patch operation direction is invalid"),
            };
        let steps = parse_steps(
            semantic.operations(),
            &source_hash,
            &target_hash,
            forward_direction,
        )?;
        let inverse_steps = parse_steps(
            inverse.operations(),
            &target_hash,
            &source_hash,
            inverse_direction,
        )?;
        if inverse_steps.iter().rev().ne(steps.iter()) {
            return invalid("ODS durable patch inverse operations differ");
        }
        let actual_effects = changed_effects(&source, &target)?;
        if patch_effects(&steps) != actual_effects
            || (source == target && !steps.is_empty())
            || (source != target && steps.is_empty())
        {
            return invalid("ODS durable patch effects do not match its package members");
        }
        let source: Arc<[u8]> = Arc::from(source);
        let target: Arc<[u8]> = Arc::from(target);
        let _source_snapshot = Package::from_vec_with(
            source.as_ref().to_vec(),
            limits,
            XmlStreamLimits::owner_default_value(),
        )?;
        let _target_snapshot = Package::from_vec_with(
            target.as_ref().to_vec(),
            limits,
            XmlStreamLimits::owner_default_value(),
        )?;
        validate_resource_count(&_source_snapshot.package, limits)?;
        validate_resource_count(&_target_snapshot.package, limits)?;
        Ok(Self {
            source,
            target,
            semantic,
            steps,
            limits,
        })
    }
}

#[derive(Clone, Debug)]
struct Branch {
    target: Arc<[u8]>,
    steps: Vec<Step>,
}

/// Why two unified package patches could not be joined.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum JoinFailure {
    /// Exact package source lineage differs.
    DifferentLineage,
    /// The branches use different finite bounds.
    DifferentLimits,
    /// Stable operation identity or semantic effects overlap.
    Conflict(ConflictSet<SubEditConflict>),
    /// A finite composition bound was exceeded.
    Limit,
    /// Disjoint semantic declarations still produced incompatible physical members.
    PhysicalOverlap,
    /// A merged package could not be validated or rebuilt.
    InvalidCandidate,
}

/// Structured recoverable join refusal.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct JoinError {
    failure: JoinFailure,
    detail: String,
}

impl JoinError {
    /// Structured refusal class.
    #[must_use]
    pub const fn failure(&self) -> &JoinFailure {
        &self.failure
    }

    /// Stable diagnostic detail without package bytes.
    #[must_use]
    pub fn detail(&self) -> &str {
        &self.detail
    }

    fn candidate(error: CoreError) -> Self {
        let detail = format!("{error}");
        let failure = if detail.contains("physical member overlap") {
            JoinFailure::PhysicalOverlap
        } else {
            JoinFailure::InvalidCandidate
        };
        Self { failure, detail }
    }

    fn from_core(error: litchi_core::SubEditJoinError<Arc<[u8]>, Branch>) -> Self {
        let failure = match error.failure() {
            SubEditJoinFailure::DifferentLineage => JoinFailure::DifferentLineage,
            SubEditJoinFailure::DifferentLimits => JoinFailure::DifferentLimits,
            SubEditJoinFailure::DuplicateId => {
                JoinFailure::Conflict(ConflictSet::new([SubEditConflict::DuplicateId(
                    error.rejected().id().to_string(),
                )]))
            },
            SubEditJoinFailure::Overlap(conflicts) => JoinFailure::Conflict(conflicts.clone()),
            SubEditJoinFailure::Limit(_) => JoinFailure::Limit,
            _ => JoinFailure::Limit,
        };
        Self {
            failure,
            detail: "ODS semantic patch join was refused".to_string(),
        }
    }
}

/// Non-applying three-way merge plan for two exact-source branches.
pub struct ThreeWayPlan {
    plan: Option<ThreeWayMergePlan<Arc<[u8]>, Branch>>,
    limits: Limits,
}

impl fmt::Debug for ThreeWayPlan {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ThreeWayPlan")
            .field("plan", &self.plan)
            .field("limits", &self.limits)
            .finish()
    }
}

impl ThreeWayPlan {
    /// Deterministically ordered semantic conflicts.
    #[must_use]
    pub fn conflicts(&self) -> Option<&ConflictSet<SubEditConflict>> {
        self.plan.as_ref().map(ThreeWayMergePlan::conflicts)
    }

    /// Resolve the complete conservative conflict group explicitly.
    pub fn resolve(&mut self, choice: MergeChoice) -> &mut Self {
        if let Some(plan) = self.plan.as_mut() {
            plan.resolve(choice);
        }
        self
    }

    /// Finish the selected plan and build one validated unified package patch.
    ///
    /// # Errors
    ///
    /// Returns an error while conflicts remain unresolved or merged package validation fails.
    pub fn finish(mut self) -> FamilyResult<Patch> {
        let plan = self
            .plan
            .take()
            .ok_or_else(|| invalid_error("ODS three-way plan was already consumed"))?;
        let joined = plan.finish().map_err(|_plan| {
            invalid_error("ODS three-way conflicts require explicit resolution")
        })?;
        Ok(joined_patch(joined, self.limits)?)
    }
}

/// One immutable package publication with durable reversible semantics.
#[derive(Debug)]
pub struct Commit {
    snapshot: Package,
    patch: Patch,
    diagnostics: Diagnostics,
    displaced: String,
}

/// The bounded publication route observed by one unified ODS commit.
///
/// `ProvenanceSplice` means that the changed `content.xml` part retained
/// checked source provenance through staging. It does not claim that every
/// unchanged ZIP member was physically copied; the common package publisher
/// may still use its conservative logical rebuild fallback.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum PublicationRoute {
    /// No exact package bytes changed.
    NoOp,
    /// The changed content part retained checked source provenance.
    ProvenanceSplice,
    /// The changed content part used the logical rebuild path.
    LogicalRebuild,
    /// A durable patch replay validated an already materialized target.
    PatchReplay,
}

/// Content-free facts about one successful unified ODS commit.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Diagnostics {
    operation_count: usize,
    changed: bool,
    candidate_reopened: bool,
    publication_route: PublicationRoute,
    calc_only: bool,
}

impl Diagnostics {
    const fn unchanged(operation_count: usize) -> Self {
        Self {
            operation_count,
            changed: false,
            candidate_reopened: false,
            calc_only: false,
            publication_route: PublicationRoute::NoOp,
        }
    }

    const fn for_changed_commit(
        operation_count: usize,
        content_provenance_spliced: bool,
        calc_only: bool,
    ) -> Self {
        Self {
            operation_count,
            changed: true,
            candidate_reopened: true,
            calc_only,
            publication_route: if content_provenance_spliced {
                PublicationRoute::ProvenanceSplice
            } else {
                PublicationRoute::LogicalRebuild
            },
        }
    }

    const fn patch_replay(changed: bool) -> Self {
        Self {
            operation_count: 0,
            changed,
            candidate_reopened: changed,
            calc_only: false,
            publication_route: PublicationRoute::PatchReplay,
        }
    }

    /// Number of semantic staging operations represented by this commit.
    #[must_use]
    pub const fn operation_count(self) -> usize {
        self.operation_count
    }

    /// Whether exact package bytes changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }

    /// Whether a changed candidate was fully reopened before publication.
    #[must_use]
    pub const fn candidate_reopened(self) -> bool {
        self.candidate_reopened
    }

    /// Whether a conditional format was retained only in the Calc catalog.
    #[must_use]
    pub const fn calc_only(self) -> bool {
        self.calc_only
    }

    /// Publication route observed by the unified transaction.
    #[must_use]
    pub const fn publication_route(self) -> PublicationRoute {
        self.publication_route
    }
}

impl Commit {
    /// Resulting immutable package.
    #[must_use]
    pub const fn package(&self) -> &Package {
        &self.snapshot
    }

    /// Durable exact-source reversible patch.
    #[must_use]
    pub const fn patch(&self) -> &Patch {
        &self.patch
    }

    /// Rules and ranges whose previous Excel maps no longer fit the sheet.
    #[must_use]
    pub fn displaced_rules(&self) -> &str {
        &self.displaced
    }

    /// Content-free commit diagnostics suitable for benchmark attribution.
    #[must_use]
    pub const fn diagnostics(&self) -> Diagnostics {
        self.diagnostics
    }

    /// Consume this publication into its immutable package.
    #[must_use]
    pub fn into_package(self) -> Package {
        self.snapshot
    }

    /// Consume this publication into its package and patch.
    #[must_use]
    pub fn into_parts(self) -> (Package, Patch) {
        (self.snapshot, self.patch)
    }
}

/// Explicit bounded undo/redo over immutable ODS package snapshots.
pub struct History {
    inner: CoreHistory<Package>,
}

impl History {
    /// Start history with the package's configured finite history bounds.
    #[must_use]
    pub fn new(snapshot: Package) -> Self {
        Self {
            inner: CoreHistory::new(snapshot.clone(), snapshot.limits.history),
        }
    }

    /// Start history whose recorded packages use the selected edit options.
    #[must_use]
    pub fn with_options(package: Package, options: EditOptions) -> Self {
        let limits = options.limits_value();
        let mut package = package;
        package.limits = limits;
        Self {
            inner: CoreHistory::new(package, limits.history),
        }
    }

    /// Current immutable package snapshot.
    #[must_use]
    pub fn current(&self) -> &Package {
        self.inner.current()
    }

    /// Whether an undo transition is available.
    #[must_use]
    pub fn can_undo(&self) -> bool {
        self.inner.can_undo()
    }

    /// Whether a redo transition is available.
    #[must_use]
    pub fn can_redo(&self) -> bool {
        self.inner.can_redo()
    }

    /// Record one exact-source commit under its serialized transfer weight.
    ///
    /// # Errors
    ///
    /// Returns an error for stale lineage, serialization failure, or history-weight refusal.
    pub fn record(&mut self, commit: Commit) -> FamilyResult<Vec<Package>> {
        if !commit.patch.is_applicable_to(self.current()) {
            return invalid_family("ODS history commit does not descend from the current snapshot");
        }
        let weight = u64::try_from(commit.patch.to_deterministic_json()?.len())
            .map_err(|_error| invalid_error("ODS history weight exceeds u64"))?;
        Ok(self
            .inner
            .record(commit.snapshot, weight)
            .map_err(patch_error)?)
    }

    /// Move one retained transition backward.
    pub fn undo(&mut self) -> bool {
        self.inner.undo()
    }

    /// Move one retained transition forward.
    pub fn redo(&mut self) -> bool {
        self.inner.redo()
    }
}

fn changed_effects(source: &[u8], target: &[u8]) -> CoreResult<Vec<String>> {
    Ok(changed_package_files(source, target)?
        .into_iter()
        .map(|(path, _target)| format!("part:{path}"))
        .collect())
}

fn composition_error(failure: &SubEditJoinFailure) -> CoreError {
    invalid_error(format!("ODS composition was refused: {failure:?}"))
}

fn invalid<T>(message: impl Into<String>) -> CoreResult<T> {
    Err(invalid_error(message))
}

fn invalid_family<T>(message: impl Into<String>) -> FamilyResult<T> {
    Err(PackageError::from(invalid_error(message)))
}

fn invalid_error(message: impl Into<String>) -> CoreError {
    CoreError::InvalidFormat(message.into())
}

fn content_validation_error(error: crate::content_validation::Error) -> CoreError {
    invalid_error(format!("ODS content-validation edit failed: {error}"))
}

pub(crate) fn is_reserved_path(path: &str) -> bool {
    CORE_PATHS.contains(&path) || path.starts_with("META-INF/")
}

fn is_xml_media_type(media_type: &str) -> bool {
    media_type == "text/xml"
        || media_type == "application/xml"
        || media_type == "application/rdf+xml"
        || media_type.ends_with("+xml")
}

fn joined_patch(joined: JoinedSubEdits<Arc<[u8]>, Branch>, limits: Limits) -> CoreResult<Patch> {
    let source = joined.lineage().clone();
    let mut branches = joined
        .into_sub_edits()
        .map(SubEdit::into_payload)
        .collect::<Vec<_>>();
    if branches.is_empty() {
        return Patch::build(source.clone(), source, Vec::new(), limits);
    }
    branches.sort_by(|left, right| {
        DiagnosticFingerprint::of(&left.target)
            .as_hex()
            .cmp(&DiagnosticFingerprint::of(&right.target).as_hex())
    });
    let targets = branches
        .iter()
        .map(|branch| branch.target.as_ref())
        .collect::<Vec<_>>();
    let target = Arc::from(merge_package_targets(&source, &targets, limits)?);
    let steps = branches
        .into_iter()
        .flat_map(|branch| branch.steps)
        .collect::<Vec<_>>();
    Patch::build(source, target, steps, limits)
}

fn merge_package_targets(source: &[u8], targets: &[&[u8]], limits: Limits) -> CoreResult<Vec<u8>> {
    let base_files = package_files(source)?;
    let target_maps = targets
        .iter()
        .map(|target| package_files(target))
        .collect::<CoreResult<Vec<_>>>()?;
    let mut paths = BTreeSet::new();
    paths.extend(base_files.keys().cloned());
    for target in &target_maps {
        paths.extend(target.keys().cloned());
    }
    let mut selected = base_files.clone();
    for path in paths {
        let base = base_files.get(&path);
        let mut changed = target_maps.iter().filter_map(|target| {
            let candidate = target.get(&path);
            (candidate != base).then_some(candidate)
        });
        let Some(first) = changed.next() else {
            continue;
        };
        if changed.any(|candidate| candidate != first) {
            return invalid(format!(
                "ODS joined branches have a physical member overlap at '{path}'"
            ));
        }
        match first {
            Some(file) => {
                selected.insert(path, file.clone());
            },
            None => {
                selected.remove(&path);
            },
        }
    }
    rebuild_selected(source, &base_files, &selected, limits)
}

fn only_blob(bundle: &BlobBundle) -> CoreResult<Vec<u8>> {
    if bundle.len() != 1 {
        return invalid("ODS durable patch must contain exactly one package blob per direction");
    }
    let id = bundle
        .ids()
        .next()
        .ok_or_else(|| invalid_error("ODS durable patch package blob is missing"))?;
    bundle
        .get(id)
        .map(<[u8]>::to_vec)
        .ok_or_else(|| invalid_error("ODS durable patch package blob cannot be resolved"))
}

fn package_files(bytes: &[u8]) -> CoreResult<BTreeMap<String, File>> {
    let package = Archive::from_bytes(bytes.to_vec())?;
    let reader = package.package().package()?;
    let mut files = BTreeMap::new();
    for path in reader.files()? {
        if matches!(path.as_str(), "mimetype" | "META-INF/manifest.xml") || path.ends_with('/') {
            continue;
        }
        let bytes = reader.get_file(&path)?;
        let media_type = reader
            .manifest()
            .get_media_type(&path)
            .unwrap_or("application/octet-stream")
            .to_string();
        files.insert(path, File { bytes, media_type });
    }
    Ok(files)
}

fn changed_package_files(source: &[u8], target: &[u8]) -> CoreResult<Vec<(String, Option<File>)>> {
    let raw_identical = raw_identical_members(source, target)
        .filter(|paths| paths.contains("META-INF/manifest.xml"));
    let source_package = Archive::from_bytes(source.to_vec())?;
    let target_package = Archive::from_bytes(target.to_vec())?;
    let source_reader = source_package.package().package()?;
    let target_reader = target_package.package().package()?;
    let mut paths = BTreeSet::new();
    paths.extend(source_reader.files()?);
    paths.extend(target_reader.files()?);
    let mut changed = Vec::new();
    for path in paths {
        if matches!(path.as_str(), "mimetype" | "META-INF/manifest.xml") || path.ends_with('/') {
            continue;
        }
        if raw_identical
            .as_ref()
            .is_some_and(|identical| identical.contains(&path))
        {
            continue;
        }
        let source_file = package_file(&source_reader, &path)?;
        let target_file = package_file(&target_reader, &path)?;
        if source_file != target_file {
            changed.push((path, target_file));
        }
    }
    Ok(changed)
}

fn package_file(
    package: &litchi_odf_common::core::package::Package<'_>,
    path: &str,
) -> CoreResult<Option<File>> {
    if !package.has_file(path) {
        return Ok(None);
    }
    Ok(Some(File {
        bytes: package.get_file(path)?,
        media_type: package
            .manifest()
            .get_media_type(path)
            .unwrap_or("application/octet-stream")
            .to_string(),
    }))
}

#[derive(Clone, Debug, PartialEq, Eq)]
struct File {
    bytes: Vec<u8>,
    media_type: String,
}

fn parse_steps(
    operations: &[PatchOperation],
    expected_source: &str,
    expected_target: &str,
    expected_direction: &str,
) -> CoreResult<Vec<Step>> {
    let mut steps = Vec::new();
    steps
        .try_reserve_exact(operations.len())
        .map_err(|_allocation_error| invalid_error("ODS patch operation allocation failed"))?;
    for operation in operations {
        let Some(op) = operation.op.strip_prefix("ods.") else {
            return invalid("durable ODS patch contains an unknown operation");
        };
        if !known_operation(op) {
            return invalid("durable ODS patch contains an unknown operation");
        }
        if operation.preconditions.get("source_sha256") != Some(&json!(expected_source))
            || operation.preconditions.get("target_sha256") != Some(&json!(expected_target))
        {
            return invalid("durable ODS patch fingerprint precondition does not match its blobs");
        }
        let object = operation
            .value
            .as_object()
            .ok_or_else(|| invalid_error("durable ODS patch operation value must be an object"))?;
        if object.get("direction").and_then(Value::as_str) != Some(expected_direction) {
            return invalid("durable ODS patch operation direction is invalid");
        }
        let effects = object
            .get("effects")
            .and_then(Value::as_array)
            .ok_or_else(|| invalid_error("durable ODS patch operation effects are missing"))?
            .iter()
            .map(|value| {
                value
                    .as_str()
                    .map(str::to_string)
                    .ok_or_else(|| invalid_error("durable ODS patch effect must be text"))
            })
            .collect::<CoreResult<Vec<_>>>()?;
        if effects.is_empty()
            || effects.windows(2).any(|pair| pair[0] >= pair[1])
            || effects.iter().any(|effect| !effect.starts_with("part:"))
        {
            return invalid("durable ODS patch effects are empty or noncanonical");
        }
        steps.push(Step {
            op: op.to_string(),
            target: operation.target.clone(),
            effects,
        });
    }
    Ok(steps)
}

fn operation_direction(operation: &PatchOperation) -> Option<&str> {
    operation
        .value
        .as_object()
        .and_then(|object| object.get("direction"))
        .and_then(Value::as_str)
}

fn known_operation(operation: &str) -> bool {
    static OPERATIONS: &[&str] = &[
        "annotation.edit",
        "cell.formula",
        "cell.rich-text",
        "cell.style",
        "chart-object.put",
        "chart.edit",
        "column.insert",
        "column.logical",
        "column.remove",
        "conditional-format.add",
        "conditional-format.edit",
        "conditional-format.remove",
        "conditional-format.set",
        "content-validation.add",
        "content-validation.edit",
        "content-validation.patch",
        "content-validation.remove",
        "content-validation.set",
        "data-pilot.edit",
        "data-style.patch",
        "database-range.auto-filter",
        "database-range.edit",
        "dde.edit",
        "definition.edit",
        "drawing-frame.put",
        "drawing-geometry.put",
        "drawing-group.put",
        "drawing-polygon.put",
        "drawing.add",
        "drawing.format",
        "drawing.put",
        "drawing.remove",
        "drawing.set",
        "extended-style-graph.put",
        "extended-style-graph.replace",
        "form.bindings",
        "form.edit",
        "form.rich",
        "metadata.edit",
        "page-break.set",
        "protection.edit",
        "rdf.edit",
        "resource.put",
        "resource.remove",
        "row.insert",
        "row.logical-batch",
        "row.remove",
        "scenario.edit",
        "settings.set",
        "sheet-metadata.edit",
        "sheet.copy",
        "sheet.insert",
        "sheet.layout",
        "sheet.move",
        "sheet.remove",
        "sheet.rename",
        "sheet.transfer",
        "sheet.view",
        "sparkline.edit",
        "style-graph.put",
        "style-graph.remove",
        "style-graph.replace",
        "style.put",
        "table-template.edit",
        "tracked-change.edit",
        "worksheet.edit",
    ];
    OPERATIONS.contains(&operation)
}

fn patch_effects(steps: &[Step]) -> Vec<String> {
    steps
        .iter()
        .flat_map(|step| step.effects.iter().cloned())
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect()
}

fn patch_error(error: PatchError) -> CoreError {
    invalid_error(format!("ODS durable patch failed: {error}"))
}

fn rebuild_selected(
    source: &[u8],
    base: &BTreeMap<String, File>,
    selected: &BTreeMap<String, File>,
    limits: Limits,
) -> CoreResult<Vec<u8>> {
    for path in ["styles.xml", "meta.xml", "settings.xml"] {
        if base.get(path) != selected.get(path) {
            return invalid(format!(
                "ODS unified merge cannot replace reserved part '{path}'"
            ));
        }
    }
    let content = selected
        .get("content.xml")
        .ok_or_else(|| invalid_error("ODS unified merge removed content.xml"))?;
    let content = std::str::from_utf8(&content.bytes)
        .map_err(|_error| invalid_error("ODS merged content.xml is not UTF-8"))?;
    let source_package = Archive::from_bytes(source.to_vec())?;
    let mut additions = Vec::new();
    let mut excluded = Vec::new();
    let mut paths = BTreeSet::new();
    paths.extend(base.keys().cloned());
    paths.extend(selected.keys().cloned());
    for path in paths {
        if matches!(path.as_str(), "content.xml" | "styles.xml" | "meta.xml") {
            continue;
        }
        if base.get(&path) == selected.get(&path) {
            continue;
        }
        excluded.push(path.clone());
        if let Some(file) = selected.get(&path) {
            validate_xml_resource(&file.media_type, &file.bytes)?;
            additions.push(Addition {
                path,
                bytes: file.bytes.clone(),
                media_type: file.media_type.clone(),
            });
        }
    }
    let bytes = rebuild_package(
        source_package.package(),
        content,
        additions,
        Vec::new(),
        excluded,
        Vec::<String>::new(),
    )?;
    validate_package_size(bytes.len(), limits)?;
    Ok(bytes)
}

fn refuse_referenced_removal(package: &Archive, path: &str) -> CoreResult<()> {
    for candidate in package.package().files()? {
        if candidate == path
            || matches!(candidate.as_str(), "mimetype" | "META-INF/manifest.xml")
            || candidate.ends_with('/')
        {
            continue;
        }
        let bytes = package.package().get_file(&candidate)?;
        let Ok(text) = std::str::from_utf8(&bytes) else {
            continue;
        };
        if text.contains(path) || text.contains(&format!("./{path}")) {
            return invalid(format!(
                "ODS resource '{path}' is referenced by retained part '{candidate}'"
            ));
        }
    }
    Ok(())
}

fn enforce_security_policy(
    snapshot: &Package,
    policy: SecurityWritePolicy,
    steps: &[Step],
    target: &[u8],
) -> CoreResult<()> {
    let package = Arc::clone(&snapshot.package);
    let reader = package.package().package()?;
    if reader.manifest().has_encrypted_entries() {
        return match policy.encryption {
            EncryptionWritePolicy::Refuse => {
                invalid("changed unified ODS transactions refuse encrypted package members")
            },
            EncryptionWritePolicy::DecryptAndReencrypt => invalid(
                "ODS decrypt/re-encrypt publication requires an unavailable credential capability",
            ),
        };
    }
    if (reader.has_file(DOCUMENT_SIGNATURE_PATH) || reader.has_file(MACRO_SIGNATURE_PATH))
        && matches!(policy.signatures, SignatureWritePolicy::Refuse)
    {
        return invalid("changed unified ODS transactions require explicit signature stripping");
    }
    let protection = crate::protection::Snapshot::parse(
        package.content_xml(),
        package.styles_xml(),
        &package.xml_limits_value(),
    )?;
    if protection.document().structure_protected == Some(true)
        || protection
            .sheets()
            .iter()
            .any(|sheet| sheet.is_protected() == Some(true))
    {
        // A durable patch can supply its own operation names. Accept only
        // the exact bytes of the isolated keyless unprotect operation.
        use crate::advanced::sheet_features::layout::{self, Layout, Target};
        if protection.document().structure_protected != Some(true)
            && let [step] = steps
            && step.op == "sheet.layout"
            && let Some(sheet) = protection.sheet(&step.target)
            && sheet.is_protected() == Some(true)
            && sheet.key.value.is_none()
            && layout::set(
                snapshot.as_bytes(),
                &sheet.name,
                Target::Sheet,
                &Layout {
                    protected: Some(false),
                    ..Layout::default()
                },
                snapshot.limits.package_bytes,
            )
            .is_ok_and(|bytes| bytes == target)
        {
            return Ok(());
        }
        return Err(crate::protection::refusal());
    }
    Ok(())
}

fn replace_resource(
    package: &Archive,
    resource: Option<&Resource>,
    path: &str,
    limits: Limits,
) -> CoreResult<Vec<u8>> {
    let additions = resource.map_or_else(Vec::new, |value| {
        vec![Addition {
            path: value.path.clone(),
            bytes: value.bytes.as_ref().to_vec(),
            media_type: value.media_type.clone(),
        }]
    });
    let bytes = rebuild_package(
        package.package(),
        package.content_xml(),
        additions,
        Vec::new(),
        [path.to_string()],
        Vec::<String>::new(),
    )?;
    validate_package_size(bytes.len(), limits)?;
    Ok(bytes)
}

fn semantic_operation(
    limits: PatchLimits,
    step: &Step,
    source_hash: &str,
    target_hash: &str,
    direction: &str,
) -> CoreResult<PatchOperation> {
    let mut preconditions = BTreeMap::new();
    preconditions.insert("source_sha256".to_string(), json!(source_hash));
    preconditions.insert("target_sha256".to_string(), json!(target_hash));
    PatchOperation::new(
        limits,
        format!("ods.{}", step.op),
        step.target.clone(),
        preconditions,
        json!({"direction":direction,"effects":step.effects}),
    )
    .map_err(patch_error)
}

fn validate_authored_parts(
    source: &[u8],
    target: &[u8],
    provenance_spliced: &BTreeSet<String>,
) -> CoreResult<()> {
    for (path, target_file) in changed_package_files(source, target)? {
        let Some(file) = target_file else {
            continue;
        };
        if is_xml_media_type(&file.media_type) && !provenance_spliced.contains(&path) {
            // Prolog whitespace (a producer's newline after the declaration)
            // is not authored content.
            let bytes = crate::package::compact_prolog_bytes(&file.bytes);
            litchi_odf_common::compact_xml::validate(
                &bytes,
                litchi_odf_common::compact_xml::Limits::default(),
            )
            .map_err(CoreError::from)?;
        }
    }
    // An unchanged manifest is the producer's (LibreOffice indents it); only
    // a manifest this edit authored must be compact.
    if provenance_spliced.contains("META-INF/manifest.xml")
        || raw_identical_members(source, target)
            .is_some_and(|paths| paths.contains("META-INF/manifest.xml"))
    {
        return Ok(());
    }
    let package = Archive::from_bytes(target.to_vec())?;
    let manifest = package.package().get_file("META-INF/manifest.xml")?;
    litchi_odf_common::compact_xml::validate(
        &manifest,
        litchi_odf_common::compact_xml::Limits::default(),
    )
    .map_err(CoreError::from)
}

fn validate_media_type(media_type: &str) -> CoreResult<()> {
    if media_type.is_empty()
        || media_type.len() > 256
        || media_type.chars().any(char::is_control)
        || media_type.chars().any(char::is_whitespace)
    {
        invalid("ODS resource media type is invalid")
    } else {
        Ok(())
    }
}

fn check_input_bytes(length: usize, limits: litchi_odf_common::SourceLimits) -> FamilyResult<()> {
    let observed = u64::try_from(length).unwrap_or(u64::MAX);
    if observed > limits.max_input_bytes() {
        return Err(PackageError::Limit {
            kind: LimitKind::Source(litchi_odf_common::SourceLimitKind::InputBytes),
            observed,
            maximum: limits.max_input_bytes(),
        });
    }
    Ok(())
}

fn copy_bytes(source: &[u8]) -> CoreResult<Vec<u8>> {
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(source.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODS package bytes",
            source,
        })?;
    bytes.extend_from_slice(source);
    Ok(bytes)
}

fn validate_package_size(length: usize, limits: Limits) -> CoreResult<()> {
    if length > limits.package_bytes {
        invalid(format!(
            "ODS package byte limit exceeded: observed {length}, limit {}",
            limits.package_bytes
        ))
    } else {
        Ok(())
    }
}

fn validate_resource_count(package: &Archive, limits: Limits) -> CoreResult<()> {
    let count = package.resource_count()?;
    if count > limits.resources {
        invalid(format!(
            "ODS resource count limit exceeded: observed {count}, limit {}",
            limits.resources
        ))
    } else {
        Ok(())
    }
}

fn validate_resource_path(path: &str) -> CoreResult<()> {
    if path.is_empty()
        || path.len() > MAX_PATH_BYTES
        || path.starts_with('/')
        || path.ends_with('/')
        || path.contains('\\')
        || path.split('/').any(|segment| {
            segment.is_empty()
                || segment == "."
                || segment == ".."
                || segment.chars().any(char::is_control)
        })
        || is_reserved_path(path)
    {
        invalid("ODS resource path is unsafe or reserved")
    } else {
        Ok(())
    }
}

pub(crate) fn validate_detached_resource_path(path: &str) -> CoreResult<()> {
    validate_resource_path(path)
}

fn validate_resource_size(length: usize, limits: Limits) -> CoreResult<()> {
    if length > limits.resource_bytes {
        invalid(format!(
            "ODS resource byte limit exceeded: observed {length}, limit {}",
            limits.resource_bytes
        ))
    } else {
        Ok(())
    }
}

fn validate_xml_resource(media_type: &str, bytes: &[u8]) -> CoreResult<()> {
    validate_media_type(media_type)?;
    if is_xml_media_type(media_type) {
        litchi_odf_common::compact_xml::validate(
            bytes,
            litchi_odf_common::compact_xml::Limits::default(),
        )
        .map_err(CoreError::from)?;
    }
    Ok(())
}

#[cfg(test)]
mod raw_package_diff_tests {
    #![allow(
        clippy::unwrap_used,
        reason = "fixed in-memory ZIP fixtures keep physical-diff assertions concise"
    )]

    use std::{
        io::{Cursor, Write},
        sync::Arc,
    };

    use litchi_core::DiagnosticFingerprint;

    use super::{
        Collision, EditOptions, Limits, Package, Patch, Resource, Step, XmlStreamLimits,
        changed_effects,
    };

    const CONTENT: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:xml="http://www.w3.org/XML/1998/namespace" office:version="1.3"><office:body><office:spreadsheet><table:table xml:id="sheet" table:name="Sheet1"/></office:spreadsheet></office:body></office:document-content>"#;
    const MIMETYPE: &str = "application/vnd.oasis.opendocument.spreadsheet";

    fn raw_package(
        compression: zip::CompressionMethod,
        resource_media_type: &str,
        resource: &[u8],
    ) -> Vec<u8> {
        let manifest = format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="{MIMETYPE}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="Pictures/opaque.bin" manifest:media-type="{resource_media_type}"/></manifest:manifest>"#
        );
        let mut output = Cursor::new(Vec::new());
        {
            let mut archive = zip::ZipWriter::new(&mut output);
            let stored = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            let selected = zip::write::SimpleFileOptions::default().compression_method(compression);
            archive.start_file("mimetype", stored).unwrap();
            archive.write_all(MIMETYPE.as_bytes()).unwrap();
            for (path, bytes) in [
                ("META-INF/manifest.xml", manifest.as_bytes()),
                ("content.xml", CONTENT.as_bytes()),
                ("Pictures/opaque.bin", resource),
            ] {
                archive.start_file(path, selected).unwrap();
                archive.write_all(bytes).unwrap();
            }
            archive.finish().unwrap();
        }
        output.into_inner()
    }

    #[test]
    fn raw_fast_path_retains_logical_fallback_semantics() {
        let source = raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"same logical payload",
        );
        let recompressed = raw_package(
            zip::CompressionMethod::Deflated,
            "application/octet-stream",
            b"same logical payload",
        );
        assert!(changed_effects(&source, &recompressed).unwrap().is_empty());

        let changed_media_type = raw_package(
            zip::CompressionMethod::Deflated,
            "image/png",
            b"same logical payload",
        );
        assert_eq!(
            changed_effects(&source, &changed_media_type).unwrap(),
            ["part:Pictures/opaque.bin"]
        );

        let changed_payload = raw_package(
            zip::CompressionMethod::Deflated,
            "application/octet-stream",
            b"different logical payload",
        );
        assert_eq!(
            changed_effects(&source, &changed_payload).unwrap(),
            ["part:Pictures/opaque.bin"]
        );
    }

    #[test]
    fn validated_package_index_is_retained_across_document_handoffs() {
        let source = raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"retained package payload",
        );
        let snapshot = Package::from_bytes(&source).unwrap();
        let spreadsheet = snapshot.workbook().unwrap();
        let facade_identity = spreadsheet.prepared_index_identity();
        assert_eq!(snapshot.prepared_index_identity(), facade_identity);
        let snapshot_source = snapshot.as_bytes().as_ptr();

        let mut edit = snapshot.edit().unwrap();
        assert_eq!(edit.as_bytes().as_ptr(), snapshot_source);
        edit.worksheets(|_| Ok(())).unwrap();
        let commit = edit.commit().unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(commit.package().prepared_index_identity(), facade_identity);

        // A repeated package-owned read must reuse the same immutable index;
        // malformed/stale physical state is still rejected by the existing
        // source-bound APIs rather than silently falling back to a guessed
        // package.
        assert!(
            commit
                .package()
                .resource("Pictures/opaque.bin")
                .unwrap()
                .is_some()
        );
        assert_eq!(commit.package().prepared_index_identity(), facade_identity);
        let malformed = Package::from_bytes(&[0x50, 0x4b, 0x03]);
        assert!(malformed.is_err());
    }

    #[test]
    fn resource_admission_stays_cold_until_edit_operation_or_commit() {
        let source = raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"lazy resource admission",
        );
        let package = Package::from_bytes(&source).unwrap();
        assert_eq!(package.package.resource_count_cached(), None);

        let edit = package.edit().unwrap();
        assert_eq!(package.package.resource_count_cached(), None);
        drop(edit);
        assert_eq!(package.package.resource_count_cached(), None);

        let reopened = Package::from_vec_with(
            source.clone(),
            Limits::default(),
            XmlStreamLimits::owner_default_value(),
        )
        .unwrap();
        assert_eq!(reopened.package.resource_count_cached(), None);
        let handed_off = Package::from_shared_package(
            Arc::clone(&reopened.package),
            Limits::default(),
            XmlStreamLimits::owner_default_value(),
        )
        .unwrap();
        assert_eq!(handed_off.package.resource_count_cached(), None);

        let defaults = Limits::default();
        let zero_resources = Limits::new(
            defaults.max_package_bytes(),
            0,
            defaults.max_resource_bytes(),
            defaults.patch(),
            defaults.composition(),
            defaults.history(),
        );
        let mut over_limit = package
            .edit_with_options(EditOptions::new().limits(zero_resources))
            .unwrap();
        assert_eq!(over_limit.package.resource_count_cached(), None);
        assert!(
            over_limit
                .put_resource(
                    Resource::new(
                        "Pictures/new.bin",
                        "application/octet-stream",
                        b"new resource".to_vec(),
                    )
                    .unwrap(),
                    Collision::Reject,
                )
                .is_err()
        );
        assert_eq!(over_limit.package.resource_count_cached(), Some(1));
        assert!(over_limit.steps.is_empty());
        assert_eq!(over_limit.as_bytes().as_ptr(), package.as_bytes().as_ptr());
        assert_eq!(package.package.resource_count_cached(), Some(1));

        let untouched = Package::from_bytes(&source).unwrap();
        assert_eq!(untouched.package.resource_count_cached(), None);
        let commit = untouched.edit().unwrap().commit().unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(untouched.package.resource_count_cached(), Some(1));
    }

    #[test]
    fn plaintext_password_open_sanitizes_snapshot_without_copying_archive_bytes() {
        let source = raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"plaintext password source",
        );
        let snapshot = Package::from_bytes_with_password(&source, "scoped-secret").unwrap();
        let source_pointer = snapshot.as_bytes().as_ptr();
        let facade_identity = snapshot.workbook().unwrap().prepared_index_identity();
        assert_eq!(snapshot.prepared_index_identity(), facade_identity);

        let mut edit = snapshot.edit().unwrap();
        assert_eq!(edit.as_bytes().as_ptr(), source_pointer);
        edit.worksheets(|_| Ok(())).unwrap();
        assert_eq!(edit.as_bytes().as_ptr(), source_pointer);
    }

    #[test]
    fn durable_patch_blobs_share_exact_package_allocations_and_hashes() {
        let source: Arc<[u8]> = Arc::from(raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"source payload",
        ));
        let target: Arc<[u8]> = Arc::from(raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"target payload",
        ));
        let source_pointer = source.as_ptr();
        let target_pointer = target.as_ptr();
        let source_hash = DiagnosticFingerprint::of(&source).as_hex();
        let target_hash = DiagnosticFingerprint::of(&target).as_hex();
        let effects = changed_effects(&source, &target).unwrap();

        let patch = Patch::build(
            Arc::clone(&source),
            Arc::clone(&target),
            vec![Step {
                op: "resource.put".to_string(),
                target: "Pictures/opaque.bin".to_string(),
                effects,
            }],
            Limits::default(),
        )
        .unwrap();

        let target_id = patch.semantic.blobs().ids().next().unwrap();
        assert_eq!(target_id.as_hex(), target_hash);
        assert_eq!(
            patch.semantic.blobs().get(target_id).map(<[u8]>::as_ptr),
            Some(target_pointer)
        );
        let inverse = patch.inverse();
        let source_id = inverse.semantic.blobs().ids().next().unwrap();
        assert_eq!(source_id.as_hex(), source_hash);
        assert_eq!(
            inverse.semantic.blobs().get(source_id).map(<[u8]>::as_ptr),
            Some(source_pointer)
        );
        assert_eq!(
            patch.operations()[0].preconditions.get("source_sha256"),
            Some(&serde_json::json!(source_hash))
        );
        assert_eq!(
            patch.operations()[0].preconditions.get("target_sha256"),
            Some(&serde_json::json!(target_hash))
        );
    }

    #[test]
    fn exact_noop_patch_reuses_one_shared_allocation_in_both_directions() {
        let source: Arc<[u8]> = Arc::from(raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"unchanged payload",
        ));
        let source_pointer = source.as_ptr();
        let source_hash = DiagnosticFingerprint::of(&source).as_hex();

        let patch = Patch::build(
            Arc::clone(&source),
            Arc::clone(&source),
            Vec::new(),
            Limits::default(),
        )
        .unwrap();

        assert!(!patch.changed());
        assert!(patch.operations().is_empty());
        assert!(patch.steps.is_empty());
        assert_eq!(patch.semantic.blobs().len(), 1);
        let target_id = patch.semantic.blobs().ids().next().unwrap();
        assert_eq!(target_id.as_hex(), source_hash);
        assert_eq!(
            patch.semantic.blobs().get(target_id).map(<[u8]>::as_ptr),
            Some(source_pointer)
        );
        let inverse = patch.inverse();
        assert_eq!(inverse.semantic.blobs().len(), 1);
        let source_id = inverse.semantic.blobs().ids().next().unwrap();
        assert_eq!(
            inverse.semantic.blobs().get(source_id).map(<[u8]>::as_ptr),
            Some(source_pointer)
        );
        assert_eq!(
            patch.to_deterministic_json().unwrap(),
            inverse.to_deterministic_json().unwrap()
        );

        let changed: Arc<[u8]> = Arc::from(raw_package(
            zip::CompressionMethod::Stored,
            "application/octet-stream",
            b"changed without an owner",
        ));
        assert!(
            Patch::build(source, changed, Vec::new(), Limits::default()).is_err(),
            "changed packages still require a semantic owner operation"
        );
    }
}

#[cfg(test)]
mod retained_xml_policy_tests {
    #![allow(
        clippy::unwrap_used,
        reason = "small in-memory packages make the policy regression deterministic"
    )]

    use super::Package;
    use crate::{Cell, CellValue, OpenOptions};
    use litchi_odf_common::{Error, LimitKind, XmlStreamLimits};

    fn strict_xml_limits() -> XmlStreamLimits {
        XmlStreamLimits::new(256 * 1024 * 1024, 1_024, 4_000_000, 1_000_000, 64 * 1024).unwrap()
    }

    fn text_cell(text: impl Into<String>) -> Cell {
        let text = text.into();
        Cell::new(CellValue::Text(text.clone()), text)
    }

    fn assert_large_cell_is_refused(package: &Package) {
        let large = "x".repeat(70 * 1024);
        let mut edit = package.edit().unwrap();
        let error = edit
            .worksheets(|worksheets| {
                worksheets.set_cell("Sheet1", 0, 0, text_cell(large))?;
                Ok(())
            })
            .unwrap_err();
        assert!(
            matches!(
                &error,
                Error::Limit {
                    kind: LimitKind::RawXml(litchi_odf_common::RawXmlLimitKind::TokenBytes),
                    maximum,
                    observed,
                } if *maximum == 64 * 1024 && *observed > *maximum
            ),
            "retained XML policy was not enforced: {error:?}"
        );
    }

    #[test]
    fn edited_and_replayed_owners_keep_explicit_xml_policy() {
        let source = Package::new().unwrap().to_bytes().unwrap();
        let options = OpenOptions::new().xml_limits(strict_xml_limits());
        let package = Package::from_bytes_with_options(&source, options).unwrap();
        assert_large_cell_is_refused(&package);

        let mut edit = package.edit().unwrap();
        edit.worksheets(|worksheets| {
            worksheets.set_cell("Sheet1", 0, 0, text_cell("small"))?;
            Ok(())
        })
        .unwrap();
        let commit = edit.commit().unwrap();
        let replay = package.apply(commit.patch()).unwrap();

        assert_large_cell_is_refused(commit.package());
        assert_large_cell_is_refused(replay.package());
    }
}
