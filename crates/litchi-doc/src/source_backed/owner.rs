//! The source-backed DOC owner and its paragraph family implementation; see
//! [`crate::source_backed`].

use crate::package::Error as PackageError;
use crate::parts::{
    fib::FileInformationBlock,
    protection::{EditProtection, ProtectionPolicy, classify_with},
};
use crate::{
    sprm::{Sprm, parse_sprms},
    sprm_operations as ops,
};
use litchi_cfb::{
    ArtifactFingerprint, OleError, OverlayError, PublishReport, SameLengthStreamSplice,
    SharedOleFile, SharedOleFileLimits, StreamSpliceLimits, ValidatedOverlayPlan,
    consts::{STGTY_ROOT, STGTY_STORAGE, STGTY_STREAM},
};
use litchi_core::{OwnedSource, Position, ReadAt, SourceVersion};
use std::{
    fmt,
    io::{self, Write},
    sync::Arc,
};

const WORD_DOCUMENT: &str = "WordDocument";
const TABLE_0: &str = "0Table";
const TABLE_1: &str = "1Table";

const FIB_MAGIC_WORD97: u16 = 0xA5EC;
const FIB_MAGIC_WORD95: u16 = 0xA5DC;
const WORD97_NFIB: u16 = 0x00C1;
/// `FibBase.nFib` of Word 97's shell template, read as Word 97 (MS-DOC
/// Appendix A note <11>).
const WORD97_SHELL_TEMPLATE_NFIB: u16 = 0x00C0;
const FIB_BASE_PREFIX: usize = 154;
const FIB_POINTER_COUNT: usize = 152;
const FIB_POINTERS: usize = 154;
const FIB_CSW: usize = 32;
const FIB_CSLW: usize = 62;
const FIB_CCP_TEXT: usize = 76;
const FIB_CCP_MACRO: usize = 88;
const FIB_FC_MIN: usize = 24;
const FIB_FC_MAC: usize = 28;
const FIB_FLAGS: usize = 10;
const FIB_NFIB: usize = 2;
const FIB_FLAG_ENCRYPTED: u16 = 0x0100;
const FIB_FLAG_TABLE_1: u16 = 0x0200;
const FIB_FLAG_OBFUSCATED: u16 = 0x8000;

const PLCFBTE_CHPX: usize = 12;
const PLCFBTE_PAPX: usize = 13;
const PLCFFLD_MOM: usize = 16;
const CLX: usize = 33;
const STTBFRMARK: usize = 51;
const DGG_INFO: usize = 50;

/// `DopBase` byte holding `fRevMarking` (0x80).
const DOP_REVISION_MARKING_BYTE: usize = 5;
const DOP_REVISION_MARKING: u8 = 0x80;
const FKP_PAGE_BYTES: usize = 512;
const FKP_PAGE_MASK: u32 = 0x003F_FFFF;
const MAX_FKP_RUNS: usize = 101;
const SCAN_CHUNK_UNITS: usize = 4_096;

const DEFAULT_MAX_FIB_BYTES: usize = 64 * 1024;
const DEFAULT_MAX_CLX_BYTES: usize = 16 * 1024 * 1024;
const DEFAULT_MAX_TABLE_BYTES: usize = 16 * 1024 * 1024;
const DEFAULT_MAX_PREFIX_UNITS: usize = 16 * 1024 * 1024;
const DEFAULT_MAX_REPLACEMENT_UNITS: usize = 1024 * 1024;
const DEFAULT_MAX_PIECES: usize = 65_536;

/// A refusal reason specific to the narrow source-backed paragraph contract.
#[non_exhaustive]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Refusal {
    /// The selected paragraph position does not exist.
    ParagraphNotFound,
    /// The paragraph has no replaceable text bytes.
    EmptyParagraph,
    /// The replacement changes the encoded UTF-16 unit count.
    LengthChange,
    /// The selected text is in an ANSI/compressed piece.
    CompressedPiece,
    /// The paragraph crosses a text-piece boundary.
    CrossPiece,
    /// A structural character is present in the selected paragraph, or text
    /// formatted as a special character whose text is a placeholder, such as
    /// a symbol or a custom note mark (`sprmCFSpec`, `sprmCSymbol`).
    StructuralContent,
    /// A field marker or field property is present.
    Field,
    /// Drawing, picture, or object data is present.
    Drawing,
    /// Revision metadata or tracked-revision properties are present.
    Revision,
    /// The CLX contains a fast-save property run.
    FastSave,
    /// A piece carries an unresolved property modifier.
    Prm,
    /// The FIB declares encryption or obfuscation.
    Encrypted,
    /// Document or range protection is active.
    Protected,
    /// Protection metadata is malformed or outside the supported grammar.
    ///
    /// The source remains readable for exact no-op operations, but no caller
    /// capability can authorize changed publication when its protection
    /// state cannot be established.
    UnknownProtection,
    /// A macro-bearing storage or stream is present.
    Macro,
    /// A signature-bearing storage or stream is present.
    Signed,
    /// The source topology is not uniquely resolvable by this owner.
    AmbiguousTopology,
    /// The source is a valid OLE container but outside this owner’s policy.
    UnsupportedSource,
    /// The source is a read-only Word-family file stored without a compound
    /// file, such as a Word for Windows 2.0 or Word for MS-DOS document.
    ReadOnly(crate::LegacyVersion),
}

impl Refusal {
    /// The shared refusal kind, by which litchi-ops classifies the refusal.
    #[must_use]
    pub const fn kind(&self) -> litchi_core::edit::RefusalKind {
        use litchi_core::edit::RefusalKind;

        match self {
            Self::ParagraphNotFound => RefusalKind::NotFound,
            Self::EmptyParagraph => RefusalKind::UnsupportedTarget,
            Self::Encrypted | Self::Protected | Self::UnknownProtection | Self::Signed => {
                RefusalKind::Protected
            },
            Self::LengthChange
            | Self::CompressedPiece
            | Self::CrossPiece
            | Self::StructuralContent
            | Self::Field
            | Self::Drawing
            | Self::Revision
            | Self::FastSave
            | Self::Prm
            | Self::Macro
            | Self::AmbiguousTopology
            | Self::UnsupportedSource
            | Self::ReadOnly(_) => RefusalKind::UnsupportedContent,
        }
    }
}

impl fmt::Display for Refusal {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        let message = match self {
            Self::ParagraphNotFound => "DOC paragraph position was not found",
            Self::EmptyParagraph => "DOC paragraph has no replaceable text",
            Self::LengthChange => "source-backed DOC paragraph replacement changes UTF-16 width",
            Self::CompressedPiece => "source-backed DOC paragraph is in a compressed piece",
            Self::CrossPiece => "source-backed DOC paragraph crosses text pieces",
            Self::StructuralContent => "DOC paragraph contains unsupported structural content",
            Self::Field => "DOC field content is outside the source-backed closure",
            Self::Drawing => "DOC drawing or object content is outside the source-backed closure",
            Self::Revision => "DOC revision content is outside the source-backed closure",
            Self::FastSave => "DOC fast-save CLX property runs are unsupported",
            Self::Prm => "DOC piece property modifiers are unsupported",
            Self::Encrypted => "encrypted or obfuscated DOC sources are unsupported",
            Self::Protected => "protected DOC sources require explicit edit authorization",
            Self::UnknownProtection => {
                "DOC protection metadata is malformed or outside the supported grammar"
            },
            Self::Macro => "macro-bearing DOC sources are unsupported",
            Self::Signed => "signed DOC sources are unsupported",
            Self::AmbiguousTopology => "DOC source topology is ambiguous",
            Self::UnsupportedSource => "DOC source is outside the safe source-backed closure",
            Self::ReadOnly(version) => {
                return write!(
                    formatter,
                    "{version} documents are read-only; the source-backed editor edits compound files"
                );
            },
        };
        formatter.write_str(message)
    }
}

/// Failure returned by a source-backed paragraph operation.
#[non_exhaustive]
#[derive(Debug)]
pub enum Error {
    /// The validated CFB reader rejected the source.
    Ole(OleError),
    /// The common equal-length CFB planner rejected the operation.
    Overlay(OverlayError),
    /// The format-level closure refused the operation.
    Refused(Refusal),
    /// A bounded source or table range was malformed.
    InvalidData(String),
    /// A configured finite limit was exceeded.
    Limit(String),
    /// A bounded allocation could not be reserved.
    Allocation {
        /// Bounded resource name.
        resource: &'static str,
        /// Allocation failure returned by the standard library.
        source: std::collections::TryReserveError,
    },
    /// A positional source or sink reported I/O failure.
    Io(io::Error),
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Ole(error) => error.fmt(formatter),
            Self::Overlay(error) => error.fmt(formatter),
            Self::Refused(error) => error.fmt(formatter),
            Self::InvalidData(message) => write!(formatter, "invalid DOC source data: {message}"),
            Self::Limit(message) => {
                write!(formatter, "DOC source-backed limit exceeded: {message}")
            },
            Self::Allocation { resource, source } => {
                write!(formatter, "could not reserve {resource}: {source}")
            },
            Self::Io(error) => error.fmt(formatter),
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Ole(error) => Some(error),
            Self::Overlay(error) => Some(error),
            Self::Allocation { source, .. } => Some(source),
            Self::Io(error) => Some(error),
            Self::Refused(_) | Self::InvalidData(_) | Self::Limit(_) => None,
        }
    }
}

impl From<OleError> for Error {
    fn from(error: OleError) -> Self {
        Self::Ole(error)
    }
}

impl From<OverlayError> for Error {
    fn from(error: OverlayError) -> Self {
        Self::Overlay(error)
    }
}

impl From<io::Error> for Error {
    fn from(error: io::Error) -> Self {
        Self::Io(error)
    }
}

/// Result type for the source-backed DOC paragraph owner.
pub type Result<T> = std::result::Result<T, Error>;

/// The refusal of a source that is not a compound file because it is a
/// flat Word-family file, which this compound-file editor cannot read, by
/// its version. Asked only once the compound-file parse failed, so a
/// compound file is read no more often.
fn flat_refusal(source: &dyn ReadAt) -> Option<Error> {
    let mut header = [0u8; crate::flat::VERSION_LEN];
    let read = source.read_at(0, &mut header).ok()?;
    let header = &header[..read];
    crate::flat::recognise(header).map(|kind| {
        Error::Refused(match kind.version(header) {
            // A Windows Write file is not read at all.
            crate::LegacyVersion::Write(crate::write::Version::WindowsWrite) => {
                Refusal::UnsupportedSource
            },
            version => Refusal::ReadOnly(version),
        })
    })
}

/// Finite limits for source-backed DOC parsing and publication.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Limits {
    max_input_bytes: u64,
    max_fib_bytes: usize,
    max_clx_bytes: usize,
    max_table_bytes: usize,
    max_prefix_units: usize,
    max_replacement_units: usize,
    max_pieces: usize,
    splice_limits: StreamSpliceLimits,
}

impl Limits {
    /// Creates a finite source-backed DOC policy.
    pub fn new(
        max_input_bytes: u64,
        max_fib_bytes: usize,
        max_clx_bytes: usize,
        max_table_bytes: usize,
        max_prefix_units: usize,
        max_replacement_units: usize,
        max_pieces: usize,
        splice_limits: StreamSpliceLimits,
    ) -> Result<Self> {
        let limits = Self {
            max_input_bytes,
            max_fib_bytes,
            max_clx_bytes,
            max_table_bytes,
            max_prefix_units,
            max_replacement_units,
            max_pieces,
            splice_limits,
        };
        limits.validate()?;
        Ok(limits)
    }

    fn validate(self) -> Result<()> {
        if self.max_input_bytes == 0
            || self.max_fib_bytes == 0
            || self.max_clx_bytes == 0
            || self.max_table_bytes == 0
            || self.max_prefix_units == 0
            || self.max_replacement_units == 0
            || self.max_pieces == 0
        {
            return Err(Error::Limit(
                "source-backed DOC limits must be non-zero".into(),
            ));
        }
        if self.max_input_bytes > SharedOleFileLimits::MAX_INPUT_BYTES {
            return Err(Error::Limit(format!(
                "input limit {} exceeds CFB maximum {}",
                self.max_input_bytes,
                SharedOleFileLimits::MAX_INPUT_BYTES
            )));
        }
        if self.max_fib_bytes < FIB_BASE_PREFIX {
            return Err(Error::Limit(format!(
                "FIB limit {} is below the required {FIB_BASE_PREFIX}-byte prefix",
                self.max_fib_bytes
            )));
        }
        Ok(())
    }

    /// Maximum complete CFB input length.
    #[must_use]
    pub const fn max_input_bytes(self) -> u64 {
        self.max_input_bytes
    }

    /// Maximum FIB byte range retained during open.
    #[must_use]
    pub const fn max_fib_bytes(self) -> usize {
        self.max_fib_bytes
    }

    /// Maximum CLX byte range read during open.
    #[must_use]
    pub const fn max_clx_bytes(self) -> usize {
        self.max_clx_bytes
    }

    /// Maximum individual table range read during validation.
    #[must_use]
    pub const fn max_table_bytes(self) -> usize {
        self.max_table_bytes
    }

    /// Maximum number of main-story UTF-16 units scanned for one selector.
    #[must_use]
    pub const fn max_prefix_units(self) -> usize {
        self.max_prefix_units
    }

    /// Maximum UTF-16 units admitted in one replacement.
    #[must_use]
    pub const fn max_replacement_units(self) -> usize {
        self.max_replacement_units
    }

    /// Maximum number of CLX pieces retained.
    #[must_use]
    pub const fn max_pieces(self) -> usize {
        self.max_pieces
    }

    /// Common CFB splice limits used by this owner.
    #[must_use]
    pub const fn splice_limits(self) -> StreamSpliceLimits {
        self.splice_limits
    }

    /// Returns a copy with a different input ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, value: u64) -> Self {
        self.max_input_bytes = value;
        self
    }

    /// Returns a copy with a different FIB ceiling.
    #[must_use]
    pub const fn with_max_fib_bytes(mut self, value: usize) -> Self {
        self.max_fib_bytes = value;
        self
    }

    /// Returns a copy with a different paragraph-prefix ceiling.
    #[must_use]
    pub const fn with_max_prefix_units(mut self, value: usize) -> Self {
        self.max_prefix_units = value;
        self
    }

    /// Returns a copy with a different replacement ceiling.
    #[must_use]
    pub const fn with_max_replacement_units(mut self, value: usize) -> Self {
        self.max_replacement_units = value;
        self
    }

    /// Returns a copy with different common splice limits.
    #[must_use]
    pub const fn with_splice_limits(mut self, value: StreamSpliceLimits) -> Self {
        self.splice_limits = value;
        self
    }
}

impl Default for Limits {
    fn default() -> Self {
        Self {
            max_input_bytes: SharedOleFileLimits::MAX_INPUT_BYTES,
            max_fib_bytes: DEFAULT_MAX_FIB_BYTES,
            max_clx_bytes: DEFAULT_MAX_CLX_BYTES,
            max_table_bytes: DEFAULT_MAX_TABLE_BYTES,
            max_prefix_units: DEFAULT_MAX_PREFIX_UNITS,
            max_replacement_units: DEFAULT_MAX_REPLACEMENT_UNITS,
            max_pieces: DEFAULT_MAX_PIECES,
            splice_limits: StreamSpliceLimits::default(),
        }
    }
}

/// Options for a source-backed DOC paragraph snapshot.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct OpenOptions {
    /// Finite source and publication limits.
    pub limits: Limits,
}

impl OpenOptions {
    /// Creates options with explicit source limits.
    #[must_use]
    pub const fn new(limits: Limits) -> Self {
        Self { limits }
    }

    /// Returns the bounded source policy.
    #[must_use]
    pub const fn limits(self) -> Limits {
        self.limits
    }
}

/// One paragraph selected by its ordinary zero-based position.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Paragraph {
    position: Position,
    text: String,
}

impl Paragraph {
    /// Position used to resolve this paragraph.
    #[must_use]
    pub const fn position(&self) -> Position {
        self.position
    }

    /// Decoded paragraph text excluding its terminating paragraph mark.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }
}

#[derive(Clone)]
struct SourceInner {
    source: Arc<dyn ReadAt>,
    /// The checked overlay plan a committed package writes; `None` for an
    /// opened package, which writes its source.
    pending: Option<Arc<ValidatedOverlayPlan>>,
    shared: Arc<SharedOleFile>,
    version: SourceVersion,
    length: u64,
    fingerprint: ArtifactFingerprint,
    limits: Limits,
    protection: EditProtection,
    protection_policy: ProtectionPolicy,
    layout: Layout,
}

#[derive(Clone)]
struct Layout {
    table_name: String,
    ccp_text: u32,
    pieces: Vec<Piece>,
    chpx: Option<Pointer>,
    papx: Option<Pointer>,
}

#[derive(Clone, Copy, Debug)]
struct Piece {
    cp_start: u32,
    cp_end: u32,
    fc: u64,
    unicode: bool,
}

#[derive(Clone)]
struct ResolvedParagraph {
    position: Position,
    cp_start: u32,
    cp_end: u32,
    fc: u64,
    expected: Arc<[u8]>,
    text: String,
}

impl fmt::Debug for SourceInner {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("SourceInner")
            .field("length", &self.length)
            .field("version", &self.version)
            .field("fingerprint", &self.fingerprint)
            .finish_non_exhaustive()
    }
}

/// Immutable positional source snapshot for safe Unicode main-story edits.
#[derive(Clone)]
pub struct Package {
    inner: Arc<SourceInner>,
}

impl fmt::Debug for Package {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Package")
            .field("length", &self.inner.length)
            .field("version", &self.inner.version)
            .field("fingerprint", &self.inner.fingerprint)
            .finish_non_exhaustive()
    }
}

impl Package {
    /// Opens a positional DOC source with the default finite limits.
    pub fn open(source: Arc<dyn ReadAt>) -> Result<Self> {
        Self::open_with_options(source, OpenOptions::default())
    }

    /// Opens a positional DOC source with an explicit protected-edit policy.
    pub fn open_with_policy(
        source: Arc<dyn ReadAt>,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        Self::open_with_options_and_policy(source, OpenOptions::default(), protection_policy)
    }

    /// Opens a positional DOC source under explicit options.
    pub fn open_with_options(source: Arc<dyn ReadAt>, options: OpenOptions) -> Result<Self> {
        Self::open_with_options_and_policy(source, options, ProtectionPolicy::default())
    }

    /// Opens a positional DOC source under explicit options and protection policy.
    pub fn open_with_options_and_policy(
        source: Arc<dyn ReadAt>,
        options: OpenOptions,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        let limits = options.limits;
        limits.validate()?;
        let length = source.len()?;
        if length > limits.max_input_bytes {
            return Err(Error::Limit(format!(
                "source length {length} exceeds {}",
                limits.max_input_bytes
            )));
        }
        let shared_limits = SharedOleFileLimits::new(limits.max_input_bytes)?;
        let version = source.version()?;
        let first_shared = Arc::new(
            SharedOleFile::open(Arc::clone(&source), shared_limits)
                .map_err(|error| flat_refusal(source.as_ref()).unwrap_or(error.into()))?,
        );
        Self::open_from_first_index(
            source,
            version,
            length,
            &first_shared,
            shared_limits,
            limits,
            protection_policy,
        )
    }

    /// Builds the snapshot over a CFB owner that is already open, such as the
    /// one a format detector produced, with the default options.
    ///
    /// See [`Self::from_shared_with_options_and_policy`].
    pub fn from_shared(shared: Arc<SharedOleFile>) -> Result<Self> {
        Self::from_shared_with_options_and_policy(
            shared,
            OpenOptions::default(),
            ProtectionPolicy::default(),
        )
    }

    /// Builds the snapshot over a CFB owner that is already open, with
    /// explicit options and protected-edit policy.
    ///
    /// A sealed owned source ([`SharedOleFile::is_owned_immutable`]) is used
    /// as is: like [`Self::from_bytes`], the open takes no second CFB index,
    /// because those bytes cannot change. Any other source takes the same
    /// second index after the opening fingerprint that
    /// [`Self::open_with_options`] takes, with `shared` standing in for that
    /// path's first index, so an adapter whose version token is stable while
    /// its bytes change is still refused.
    ///
    /// `options.limits` bounds the input length and every semantic read. The
    /// adopted index keeps the directory and allocation-table ceilings it was
    /// opened under.
    ///
    /// # Errors
    ///
    /// Returns the errors [`Self::open_with_options_and_policy`] returns.
    pub fn from_shared_with_options_and_policy(
        shared: Arc<SharedOleFile>,
        options: OpenOptions,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        let limits = options.limits;
        limits.validate()?;
        let source = shared.source_arc();
        let length = source.len()?;
        if length > limits.max_input_bytes {
            return Err(Error::Limit(format!(
                "source length {length} exceeds {}",
                limits.max_input_bytes
            )));
        }
        if length != shared.file_size() {
            return Err(Error::Overlay(OverlayError::Unavailable {
                reason: format!(
                    "source length {length} differs from the CFB index length {}",
                    shared.file_size()
                ),
            }));
        }
        let version = shared.captured_source_version();
        if !shared.is_owned_immutable() {
            let shared_limits = SharedOleFileLimits::new(limits.max_input_bytes)?;
            return Self::open_from_first_index(
                source,
                version,
                length,
                &shared,
                shared_limits,
                limits,
                protection_policy,
            );
        }
        ensure_source_identity(&source, version, length)?;
        if shared.source_version()? != version {
            return Err(Error::Overlay(OverlayError::SourceChanged {
                expected: version,
                observed: shared.source_version()?,
            }));
        }
        // The single-index capture of `open_owned_source_with_policy`, on the
        // same rule: the sealed bytes cannot change, and this fingerprint's
        // partner is `finish_open`'s `final_fingerprint`.
        let opening_fingerprint = shared.caller_bracketed_identity_fingerprint()?;
        ensure_source_identity(&source, version, length)?;
        Self::finish_open(
            source,
            version,
            length,
            opening_fingerprint,
            shared,
            limits,
            protection_policy,
        )
    }

    /// The generic positional open after its first CFB index exists: capture
    /// the opening identity, then bind a second index to it.
    fn open_from_first_index(
        source: Arc<dyn ReadAt>,
        version: SourceVersion,
        length: u64,
        first_shared: &SharedOleFile,
        shared_limits: SharedOleFileLimits,
        limits: Limits,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        ensure_source_identity(&source, version, length)?;
        if first_shared.source_version()? != version {
            return Err(Error::Overlay(OverlayError::SourceChanged {
                expected: version,
                observed: first_shared.source_version()?,
            }));
        }
        // The opening identity takes one complete scan, not two.  Its
        // comparison partner is `finish_open`'s own `final_fingerprint`, which
        // this open already reads and compares, so the read-twice-compare is
        // still closed — by the caller's outer bracket instead of by a
        // confirming scan inside the call.
        let opening_fingerprint = first_shared.caller_bracketed_identity_fingerprint()?;
        ensure_source_identity(&source, version, length)?;
        // Reopen after the first complete fingerprint.  This binds the
        // directory/FAT index used below to the same bytes that supplied the
        // opening identity even when a custom adapter lies about its token.
        //
        // The confirming scan removed above was also what made a mutation of
        // this artifact's own CFB index report `SourceFingerprintChanged`
        // rather than letting this parse blame the file for damage the
        // caller's writer did.  Such an observation is relocated onto the error
        // branch, which is what `relocate_structural_cfb_error` does here.
        let shared = match SharedOleFile::open(Arc::clone(&source), shared_limits) {
            Ok(index) => Arc::new(index),
            Err(error) => {
                return Err(relocate_structural_cfb_error(
                    first_shared,
                    opening_fingerprint,
                    error,
                ));
            },
        };
        ensure_source_identity(&source, version, length)?;
        if shared.source_version()? != version {
            return Err(Error::Overlay(OverlayError::SourceChanged {
                expected: version,
                observed: shared.source_version()?,
            }));
        }
        Self::finish_open(
            source,
            version,
            length,
            opening_fingerprint,
            shared,
            limits,
            protection_policy,
        )
    }

    /// Completes the semantic DOC checks after the immutable CFB index has
    /// been opened and its source identity has been captured.
    ///
    /// The ordinary `ReadAt` path intentionally opens a second index after
    /// the first fingerprint.  That protects callers whose adapter exposes a
    /// stable token while its bytes can still change.  The owned-byte path
    /// below can safely call this helper with its first index because the
    /// adapter is created here and cannot be mutated by a caller.
    fn finish_open(
        source: Arc<dyn ReadAt>,
        version: SourceVersion,
        length: u64,
        opening_fingerprint: ArtifactFingerprint,
        shared: Arc<SharedOleFile>,
        limits: Limits,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        reject_container_components(&shared)?;
        let (table_name, fib) = read_fib(&shared, limits)?;
        let protection = reject_fib_policy(&shared, &table_name, &fib, limits)?;
        let clx_pointer = fib
            .pointer(CLX)
            .ok_or(Error::Refused(Refusal::UnsupportedSource))?;
        if clx_pointer.length == 0 {
            return Err(Error::Refused(Refusal::UnsupportedSource));
        }
        if clx_pointer.length > limits.max_clx_bytes as u64 {
            return Err(Error::Limit(format!(
                "CLX length {} exceeds {}",
                clx_pointer.length, limits.max_clx_bytes
            )));
        }
        let clx = read_table_range(
            &shared,
            &table_name,
            clx_pointer,
            limits.max_clx_bytes,
            "CLX",
        )?;
        let pieces = parse_clx(
            &clx,
            shared.stream_len(&[WORD_DOCUMENT])?,
            fib.ccp_text,
            fib.fc_min,
            fib.fc_mac,
            limits,
        )?;
        let final_fingerprint = identity_fingerprint(&shared, limits)?;
        ensure_source_identity(&source, version, length)?;
        if final_fingerprint != opening_fingerprint {
            return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
                expected: opening_fingerprint,
                observed: final_fingerprint,
            }));
        }
        // The third identity call is gone.  Its two complete scans bracketed
        // one `ensure_source_identity` and nothing else — no byte of the
        // artifact was consumed between the second call's confirming scan and
        // the third call's planning scan — so every mutation it refused is
        // refused instead by `ensure_current`, with the same
        // `SourceFingerprintChanged`, at the first access that consumes a byte.
        // The cheap identity check it bracketed is retained even though no byte
        // is read between it and the one above: the open's five
        // `ensure_source_identity` points must stay untouched, and a defence is
        // never dropped on performance grounds.
        ensure_source_identity(&source, version, length)?;
        Ok(Self {
            inner: Arc::new(SourceInner {
                source,
                pending: None,
                shared,
                version,
                length,
                fingerprint: final_fingerprint,
                limits,
                protection,
                protection_policy,
                layout: Layout {
                    table_name,
                    ccp_text: fib.ccp_text,
                    pieces,
                    chpx: fib.pointer(PLCFBTE_CHPX),
                    papx: fib.pointer(PLCFBTE_PAPX),
                },
            }),
        })
    }

    /// Opens an owned byte vector after validating its CFB/DOC structure.
    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        Self::from_bytes_with_policy(bytes, ProtectionPolicy::default())
    }

    /// Opens owned DOC bytes with an explicit protected-edit policy.
    pub fn from_bytes_with_policy(
        bytes: Vec<u8>,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        let source: Arc<dyn ReadAt> = Arc::new(OwnedSource::new(bytes));
        Self::open_owned_source_with_policy(source, OpenOptions::default(), protection_policy)
    }

    /// Opens a source whose immutable ownership was established by this
    /// module.  Unlike the general `ReadAt` entry point, this path does not
    /// parse the same CFB index twice: the source bytes are held by the
    /// private `OwnedSource` adapter, so the opening fingerprint and the
    /// validated index necessarily describe the same immutable bytes.
    #[cfg(test)]
    fn open_owned_source(source: Arc<dyn ReadAt>, options: OpenOptions) -> Result<Self> {
        Self::open_owned_source_with_policy(source, options, ProtectionPolicy::default())
    }

    fn open_owned_source_with_policy(
        source: Arc<dyn ReadAt>,
        options: OpenOptions,
        protection_policy: ProtectionPolicy,
    ) -> Result<Self> {
        let limits = options.limits;
        limits.validate()?;
        let length = source.len()?;
        if length > limits.max_input_bytes {
            return Err(Error::Limit(format!(
                "source length {length} exceeds {}",
                limits.max_input_bytes
            )));
        }
        let shared_limits = SharedOleFileLimits::new(limits.max_input_bytes)?;
        let version = source.version()?;
        let shared = Arc::new(
            SharedOleFile::open(Arc::clone(&source), shared_limits)
                .map_err(|error| flat_refusal(source.as_ref()).unwrap_or(error.into()))?,
        );
        ensure_source_identity(&source, version, length)?;
        if shared.source_version()? != version {
            return Err(Error::Overlay(OverlayError::SourceChanged {
                expected: version,
                observed: shared.source_version()?,
            }));
        }
        // The same single-scan capture as the generic path above, on the same
        // rule: this is not the last identity call of the operation, and its
        // partner is `finish_open`'s `final_fingerprint`.  Here the outer
        // bracket is belt to the braces of ownership — `OwnedSource` is
        // constructed in this module and never handed out, so these bytes
        // cannot change at all.
        let opening_fingerprint = shared.caller_bracketed_identity_fingerprint()?;
        ensure_source_identity(&source, version, length)?;
        Self::finish_open(
            source,
            version,
            length,
            opening_fingerprint,
            shared,
            limits,
            protection_policy,
        )
    }

    /// Parses and validates a borrowed byte slice by taking one owned copy.
    pub fn parse(bytes: &[u8]) -> Result<Self> {
        let maximum = Limits::default().max_input_bytes;
        let length = u64::try_from(bytes.len())
            .map_err(|_error| Error::Limit("borrowed source length does not fit u64".into()))?;
        if length > maximum {
            return Err(Error::Limit(format!(
                "borrowed source length {} exceeds {maximum}",
                bytes.len()
            )));
        }
        let mut owned = Vec::new();
        owned
            .try_reserve_exact(bytes.len())
            .map_err(|source| Error::Allocation {
                resource: "DOC borrowed source bytes",
                source,
            })?;
        owned.extend_from_slice(bytes);
        Self::from_bytes(owned)
    }

    /// Source version captured at open.
    ///
    /// # Retained state, not a fresh observation
    ///
    /// This and the four accessors below return values captured when the open
    /// returned; none of them reads the source, and so none of them can refuse
    /// a source that changed since.  The open's identity fence ends one
    /// identity call before its return, so a mutation that first becomes
    /// visible between that last comparison and the open's return is no longer
    /// refused *by the open*: it is refused by the first call that consumes a
    /// byte.  Every such path — [`Self::paragraph`], [`Self::edit_paragraph`],
    /// [`Self::apply_paragraph`] and [`Self::write_to`] — goes through the same
    /// complete-artifact comparison and returns
    /// `Overlay(SourceFingerprintChanged)`, so no byte is ever served past a
    /// fence.  A caller that opens and then reads only these accessors is
    /// reading what the open saw, which may no longer be what the source holds.
    #[must_use]
    pub fn source_version(&self) -> SourceVersion {
        self.inner.version
    }

    /// Complete source-artifact fingerprint captured at open.
    ///
    /// Retained state; see [`Self::source_version`] for what that means.
    #[must_use]
    pub fn fingerprint(&self) -> ArtifactFingerprint {
        self.inner.fingerprint
    }

    /// Complete source byte length captured at open.
    ///
    /// Retained state; see [`Self::source_version`].
    #[must_use]
    pub fn len(&self) -> u64 {
        self.inner.length
    }

    /// Whether the source artifact is empty.
    ///
    /// Retained state; see [`Self::source_version`].
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.inner.length == 0
    }

    /// Returns the configured finite source limits.
    ///
    /// Retained state; see [`Self::source_version`].
    #[must_use]
    pub fn limits(&self) -> Limits {
        self.inner.limits
    }

    /// Reads one paragraph using its zero-based main-story position.
    pub fn paragraph(&self, position: Position) -> Result<Paragraph> {
        let resolved = self.resolve(position)?;
        Ok(Paragraph {
            position,
            text: resolved.text,
        })
    }

    /// Starts an isolated source-backed transaction for one paragraph.
    ///
    /// Construction retains the source and position only. Paragraph
    /// resolution is deferred until [`Edit::text`], [`Edit::set_text`], or
    /// [`Edit::commit`].
    pub fn edit_paragraph(&self, position: Position) -> Result<Edit> {
        Ok(Edit {
            source: self.clone(),
            position,
            resolved: None,
            replacement: None,
        })
    }

    /// Replays a paragraph patch onto a package with the exact source
    /// version and fingerprint the patch was made from (the package it was
    /// committed on, or an equal reopen of it).
    ///
    /// # Errors
    ///
    /// Returns an overlay refusal for another source or a replay whose
    /// target differs, and the commit errors of [`Edit::commit`].
    pub fn apply_paragraph(&self, patch: &Patch) -> Result<Commit> {
        self.ensure_current()?;
        if self.source_version() != patch.before.source_version() {
            return Err(Error::Overlay(OverlayError::SourceChanged {
                expected: patch.before.source_version(),
                observed: self.source_version(),
            }));
        }
        if self.fingerprint() != patch.before.fingerprint() {
            return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
                expected: patch.before.fingerprint(),
                observed: self.fingerprint(),
            }));
        }
        let Some(operation) = patch.operation.clone() else {
            return publish_noop(self.clone(), patch.position);
        };
        let commit = publish_operation(self.clone(), operation)?;
        if commit.package().fingerprint() != patch.after.fingerprint() {
            return Err(Error::Overlay(OverlayError::TargetFingerprintChanged {
                expected: patch.after.fingerprint(),
                observed: commit.package().fingerprint(),
            }));
        }
        Ok(commit)
    }

    /// Streams this package's exact bytes: the checked overlay output for a
    /// committed package, the source (through a checked identity plan) for
    /// an opened one.
    ///
    /// # Errors
    ///
    /// Returns a source-changed, overlay or sink error; a sink failure may
    /// leave a prefix in the sink.
    pub fn write_to<W: Write>(&self, writer: &mut W) -> Result<PublishReport> {
        self.output_plan()?.write_to(writer).map_err(Error::Overlay)
    }

    /// Atomically replaces `path` with this package's exact bytes through
    /// the common synced sibling-temp/atomic-rename path.
    ///
    /// # Errors
    ///
    /// As [`Self::write_to`], plus the atomic-rename errors.
    pub fn save(&self, path: impl AsRef<std::path::Path>) -> Result<PublishReport> {
        self.output_plan()?.save(path).map_err(Error::Overlay)
    }

    /// [`Self::save`] at a caller-chosen
    /// [`Durability`](litchi_core::Durability); see
    /// [`litchi_cfb::ValidatedOverlayPlan::save_with_durability`].
    ///
    /// # Errors
    ///
    /// As [`Self::save`].
    pub fn save_with_durability(
        &self,
        path: impl AsRef<std::path::Path>,
        durability: litchi_core::Durability,
    ) -> Result<PublishReport> {
        self.output_plan()?
            .save_with_durability(path, durability)
            .map_err(Error::Overlay)
    }

    /// The plan this package writes: the committed plan, or a checked
    /// identity plan of the opened source.
    fn output_plan(&self) -> Result<Arc<ValidatedOverlayPlan>> {
        if let Some(plan) = &self.inner.pending {
            return Ok(Arc::clone(plan));
        }
        self.ensure_current()?;
        let plan = self
            .inner
            .shared
            .plan_same_length_stream_splices(Vec::new(), self.inner.limits.splice_limits)?;
        if plan.source_fingerprint() != self.fingerprint() {
            return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
                expected: self.fingerprint(),
                observed: plan.source_fingerprint(),
            }));
        }
        Ok(Arc::new(plan))
    }

    fn resolve(&self, position: Position) -> Result<ResolvedParagraph> {
        self.ensure_current()?;
        let resolved = resolve_paragraph(
            &self.inner.shared,
            &self.inner.layout,
            position,
            self.inner.limits,
        )?;
        reject_selected_property_dependencies(
            &self.inner.shared,
            &self.inner.layout,
            &resolved,
            self.inner.limits,
        )?;
        self.ensure_current()?;
        Ok(resolved)
    }

    fn ensure_current(&self) -> Result<()> {
        ensure_source_identity(&self.inner.source, self.inner.version, self.inner.length)?;
        // One complete scan, compared against the digest this snapshot retained
        // at open and again against `confirmed` below.  Two outer comparisons,
        // neither of them inside the call.
        let observed = self.inner.shared.caller_bracketed_identity_fingerprint()?;
        ensure_source_identity(&self.inner.source, self.inner.version, self.inner.length)?;
        if observed != self.inner.fingerprint {
            return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
                expected: self.inner.fingerprint,
                observed,
            }));
        }
        let confirmed = identity_fingerprint(&self.inner.shared, self.inner.limits)?;
        ensure_source_identity(&self.inner.source, self.inner.version, self.inner.length)?;
        if confirmed != observed {
            return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
                expected: observed,
                observed: confirmed,
            }));
        }
        Ok(())
    }
}

/// One staged, equal-UTF-16-width paragraph replacement. Dropping it
/// discards it.
pub struct Edit {
    source: Package,
    position: Position,
    resolved: Option<ResolvedParagraph>,
    replacement: Option<String>,
}

impl fmt::Debug for Edit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Edit")
            .field("position", &self.position)
            .field(
                "text_units",
                &self
                    .resolved
                    .as_ref()
                    .map(|resolved| resolved.text.encode_utf16().count()),
            )
            .field("staged", &self.replacement.is_some())
            .finish()
    }
}

impl Edit {
    fn ensure_resolved(&mut self) -> Result<&ResolvedParagraph> {
        if self.resolved.is_none() {
            self.resolved = Some(self.source.resolve(self.position)?);
        }
        self.resolved
            .as_ref()
            .ok_or_else(|| Error::InvalidData("DOC paragraph edit was not initialized".into()))
    }

    /// Source text currently read for the selected paragraph.
    pub fn text(&mut self) -> Result<&str> {
        Ok(&self.ensure_resolved()?.text)
    }

    /// Selected ordinary paragraph position.
    #[must_use]
    pub const fn position(&self) -> Position {
        self.position
    }

    /// Stages a replacement only when UTF-16 width is unchanged.
    pub fn set_text(&mut self, value: impl Into<String>) -> Result<()> {
        let candidate = value.into();
        let max_replacement_units = self.source.inner.limits.max_replacement_units;
        let units = candidate.encode_utf16().count();
        if units > max_replacement_units {
            return Err(Error::Limit(format!(
                "replacement units {units} exceed {}",
                max_replacement_units
            )));
        }
        let resolved = self.ensure_resolved()?;
        if units != resolved.text.encode_utf16().count() {
            return Err(Error::Refused(Refusal::LengthChange));
        }
        self.replacement = Some(candidate);
        Ok(())
    }

    /// Publishes the checked same-length replacement.
    pub fn commit(mut self) -> Result<Commit> {
        self.ensure_resolved()?;
        let resolved = self
            .resolved
            .take()
            .ok_or_else(|| Error::InvalidData("DOC paragraph edit was not initialized".into()))?;
        let replacement = self.replacement.unwrap_or_else(|| resolved.text.clone());
        publish(self.source, resolved, replacement)
    }
}

/// Content-free evidence for one source-backed paragraph publication.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Diagnostics {
    position: Position,
    changed_spans: usize,
    replacement_bytes: u64,
    source_bytes: u64,
    source_fingerprint: ArtifactFingerprint,
    target_fingerprint: ArtifactFingerprint,
    source_version: SourceVersion,
    target_version: SourceVersion,
}

impl Diagnostics {
    /// Whether the commit changed the package's bytes.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed_spans > 0
    }

    /// Selected paragraph position.
    #[must_use]
    pub const fn position(self) -> Position {
        self.position
    }

    /// Alias for [`Self::position`].
    #[must_use]
    pub const fn target(self) -> Position {
        self.position
    }

    /// Number of physical CFB spans changed by the splice.
    #[must_use]
    pub const fn changed_spans(self) -> usize {
        self.changed_spans
    }

    /// Replacement bytes submitted to the CFB planner.
    #[must_use]
    pub const fn replacement_bytes(self) -> u64 {
        self.replacement_bytes
    }

    /// Complete source CFB length.
    #[must_use]
    pub const fn source_bytes(self) -> u64 {
        self.source_bytes
    }

    /// Exact source fingerprint used before publication.
    #[must_use]
    pub const fn source_fingerprint(self) -> ArtifactFingerprint {
        self.source_fingerprint
    }

    /// Exact target fingerprint produced by the plan.
    #[must_use]
    pub const fn target_fingerprint(self) -> ArtifactFingerprint {
        self.target_fingerprint
    }

    /// Source version checked before planning.
    #[must_use]
    pub const fn source_version(self) -> SourceVersion {
        self.source_version
    }

    /// Composed target version.
    #[must_use]
    pub const fn target_version(self) -> SourceVersion {
        self.target_version
    }
}

/// A published source-backed paragraph edit: the committed package, its
/// exact-source patch and diagnostics.
pub(super) type Commit = litchi_core::edit::Commit<Package, Patch, Diagnostics>;

/// A source-checked reversible equal-length DOC paragraph splice.
#[derive(Clone)]
pub struct Patch {
    before: Package,
    after: Package,
    position: Position,
    operation: Option<Operation>,
}

impl fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("source_version", &self.before.source_version())
            .field("target_version", &self.after.source_version())
            .field("has_operation", &self.operation.is_some())
            .finish()
    }
}

impl Patch {
    /// Exact source snapshot required for forward application.
    #[must_use]
    pub const fn source(&self) -> &Package {
        &self.before
    }

    /// Exact target snapshot produced by forward application.
    #[must_use]
    pub const fn target(&self) -> &Package {
        &self.after
    }

    /// Exact source-artifact fingerprint required for application.
    #[must_use]
    pub fn source_fingerprint(&self) -> ArtifactFingerprint {
        self.before.fingerprint()
    }

    /// Exact target-artifact fingerprint produced by application.
    #[must_use]
    pub fn target_fingerprint(&self) -> ArtifactFingerprint {
        self.after.fingerprint()
    }

    /// Whether applying this patch changes no bytes.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        self.operation.is_none()
    }

    /// Returns the exact-source-checked inverse patch.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            before: self.after.clone(),
            after: self.before.clone(),
            position: self.position,
            operation: self.operation.as_ref().map(Operation::inverse),
        }
    }
}

#[derive(Clone)]
struct Operation {
    position: Position,
    cp_start: u32,
    cp_end: u32,
    fc: u64,
    expected: Arc<[u8]>,
    replacement: Arc<[u8]>,
    before_text: String,
    after_text: String,
}

impl Operation {
    fn inverse(&self) -> Self {
        Self {
            position: self.position,
            cp_start: self.cp_start,
            cp_end: self.cp_end,
            fc: self.fc,
            expected: Arc::clone(&self.replacement),
            replacement: Arc::clone(&self.expected),
            before_text: self.after_text.clone(),
            after_text: self.before_text.clone(),
        }
    }
}

fn publish(source: Package, resolved: ResolvedParagraph, replacement: String) -> Result<Commit> {
    if replacement == resolved.text {
        return publish_noop(source, resolved.position);
    }
    let replacement_units = replacement.encode_utf16().count();
    if replacement_units > source.inner.limits.max_replacement_units {
        return Err(Error::Limit(format!(
            "replacement units {replacement_units} exceed {}",
            source.inner.limits.max_replacement_units
        )));
    }
    let expected_units = resolved.text.encode_utf16().count();
    if replacement_units != expected_units {
        return Err(Error::Refused(Refusal::LengthChange));
    }
    let replacement_bytes = encode_utf16_le(&replacement)?;
    if replacement_bytes.len() != resolved.expected.len() {
        return Err(Error::InvalidData(
            "UTF-16 replacement width disagrees with the selected source range".into(),
        ));
    }
    let operation = Operation {
        position: resolved.position,
        cp_start: resolved.cp_start,
        cp_end: resolved.cp_end,
        fc: resolved.fc,
        expected: Arc::clone(&resolved.expected),
        replacement: Arc::from(replacement_bytes),
        before_text: resolved.text,
        after_text: replacement,
    };
    publish_operation(source, operation)
}

fn publish_noop(source: Package, position: Position) -> Result<Commit> {
    source.ensure_current()?;
    let plan = source
        .inner
        .shared
        .plan_same_length_stream_splices(Vec::new(), source.inner.limits.splice_limits)?;
    let observed = plan.source_fingerprint();
    if observed != source.fingerprint() {
        return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
            expected: source.fingerprint(),
            observed,
        }));
    }
    source.ensure_current()?;
    let diagnostics = Diagnostics {
        position,
        changed_spans: plan.changed_spans(),
        replacement_bytes: 0,
        source_bytes: source.len(),
        source_fingerprint: observed,
        target_fingerprint: plan.target_fingerprint(),
        source_version: source.source_version(),
        target_version: source.source_version(),
    };
    drop(plan);
    let patch = Patch {
        before: source.clone(),
        after: source.clone(),
        position,
        operation: None,
    };
    Ok(Commit::new(source, patch, diagnostics))
}

fn publish_operation(source: Package, operation: Operation) -> Result<Commit> {
    authorize_changed_source(&source)?;
    source.ensure_current()?;
    let current = source.resolve(operation.position)?;
    if current.cp_start != operation.cp_start
        || current.cp_end != operation.cp_end
        || current.fc != operation.fc
        || current.expected.as_ref() != operation.expected.as_ref()
        || current.text != operation.before_text
    {
        return Err(Error::Overlay(OverlayError::PreconditionFailed {
            path: vec![WORD_DOCUMENT.to_string()],
            offset: operation.fc,
        }));
    }
    let (plan, candidate) = source
        .inner
        .shared
        .plan_same_length_stream_splices_with_owner(
            vec![SameLengthStreamSplice::new(
                vec![WORD_DOCUMENT.to_string()],
                operation.fc,
                Arc::clone(&operation.expected),
                Arc::clone(&operation.replacement),
            )],
            source.inner.limits.splice_limits,
            |composed| {
                let candidate_source: Arc<dyn ReadAt> = Arc::new(composed.clone());
                let candidate = Package::open_with_options_and_policy(
                    Arc::clone(&candidate_source),
                    OpenOptions::new(source.inner.limits),
                    source.inner.protection_policy.clone(),
                )?;
                let candidate_paragraph = candidate.resolve(operation.position)?;
                if candidate_paragraph.cp_start != operation.cp_start
                    || candidate_paragraph.cp_end != operation.cp_end
                    || candidate_paragraph.fc != operation.fc
                    || candidate_paragraph.expected.as_ref() != operation.replacement.as_ref()
                    || candidate_paragraph.text != operation.after_text
                {
                    return Err(Error::InvalidData(
                        "candidate DOC source failed paragraph readback".into(),
                    ));
                }
                Ok(candidate)
            },
        )?;
    let observed_source = plan.source_fingerprint();
    if observed_source != source.fingerprint() {
        return Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
            expected: source.fingerprint(),
            observed: observed_source,
        }));
    }
    source.ensure_current()?;
    let candidate = candidate.ok_or_else(|| {
        Error::InvalidData("changed DOC splice did not produce an owner candidate".into())
    })?;
    if candidate.fingerprint() != plan.target_fingerprint() {
        return Err(Error::Overlay(OverlayError::TargetFingerprintChanged {
            expected: plan.target_fingerprint(),
            observed: candidate.fingerprint(),
        }));
    }
    let target_version = candidate.source_version();
    let replacement_bytes = u64::try_from(operation.replacement.len())
        .map_err(|_error| Error::Limit("replacement byte count does not fit u64".into()))?;
    let diagnostics = Diagnostics {
        position: operation.position,
        changed_spans: plan.changed_spans(),
        replacement_bytes,
        source_bytes: source.len(),
        source_fingerprint: observed_source,
        target_fingerprint: plan.target_fingerprint(),
        source_version: source.source_version(),
        target_version,
    };
    let mut candidate = candidate;
    Arc::make_mut(&mut candidate.inner).pending = Some(Arc::new(plan));
    let patch = Patch {
        before: source,
        after: candidate.clone(),
        position: operation.position,
        operation: Some(operation),
    };
    Ok(Commit::new(candidate, patch, diagnostics))
}

#[derive(Clone, Copy)]
struct Pointer {
    offset: u64,
    length: u64,
}

struct Fib {
    flags: u16,
    ccp_text: u32,
    ccp_macro: u32,
    fc_min: u32,
    fc_mac: u32,
    pointers: Vec<Pointer>,
    raw: Vec<u8>,
}

impl Fib {
    fn pointer(&self, index: usize) -> Option<Pointer> {
        self.pointers.get(index).copied()
    }
}

fn read_fib(shared: &SharedOleFile, limits: Limits) -> Result<(String, Fib)> {
    if limits.max_fib_bytes < FIB_BASE_PREFIX {
        return Err(Error::Limit(format!(
            "FIB limit {} is below the required {FIB_BASE_PREFIX}-byte prefix",
            limits.max_fib_bytes
        )));
    }
    let word_len = shared.stream_len(&[WORD_DOCUMENT])?;
    if word_len < FIB_BASE_PREFIX as u64 {
        return Err(Error::InvalidData(
            "WordDocument is shorter than the FIB prefix".into(),
        ));
    }
    let mut prefix = try_zeroed(FIB_BASE_PREFIX, "DOC FIB prefix")?;
    shared.read_stream_range(&[WORD_DOCUMENT], 0, &mut prefix)?;
    let magic = read_u16(&prefix, 0, "FIB magic")?;
    if magic != FIB_MAGIC_WORD97 && magic != FIB_MAGIC_WORD95 {
        return Err(Error::InvalidData(format!(
            "FIB magic 0x{magic:04X} is not a DOC FIB"
        )));
    }
    let nfib = read_u16(&prefix, FIB_NFIB, "FIB nFib")?;
    if nfib < WORD97_NFIB && nfib != WORD97_SHELL_TEMPLATE_NFIB {
        return Err(Error::Refused(Refusal::UnsupportedSource));
    }
    if read_u16(&prefix, FIB_CSW, "FIB csw")? != 0x000E {
        return Err(Error::InvalidData("FIB csw is not 0x000E".into()));
    }
    if read_u16(&prefix, FIB_CSLW, "FIB cslw")? != 0x0016 {
        return Err(Error::InvalidData("FIB cslw is not 0x0016".into()));
    }
    let flags = read_u16(&prefix, FIB_FLAGS, "FIB flags")?;
    if flags & (FIB_FLAG_ENCRYPTED | FIB_FLAG_OBFUSCATED) != 0 {
        return Err(Error::Refused(Refusal::Encrypted));
    }
    if read_u32(&prefix, FIB_CCP_MACRO, "FIB ccpMcr")? != 0 {
        return Err(Error::Refused(Refusal::Macro));
    }
    let count = usize::from(read_u16(&prefix, FIB_POINTER_COUNT, "FIB pointer count")?);
    let pointer_bytes = count
        .checked_mul(8)
        .ok_or_else(|| Error::Limit("FIB pointer array size overflows usize".into()))?;
    let fib_len = FIB_POINTERS
        .checked_add(pointer_bytes)
        .ok_or_else(|| Error::Limit("FIB size overflows usize".into()))?;
    if fib_len > limits.max_fib_bytes {
        return Err(Error::Limit(format!(
            "FIB length {fib_len} exceeds {}",
            limits.max_fib_bytes
        )));
    }
    let fib_len_u64 = u64::try_from(fib_len)
        .map_err(|_error| Error::Limit("FIB length does not fit u64".into()))?;
    if fib_len_u64 > word_len {
        return Err(Error::InvalidData(
            "FIB pointer array exceeds WordDocument".into(),
        ));
    }
    let csw_offset = fib_len_u64;
    let csw_end = csw_offset
        .checked_add(2)
        .ok_or_else(|| Error::Limit("FIB cswNew range overflows".into()))?;
    if csw_end > word_len {
        return Err(Error::InvalidData(
            "FIB cswNew field exceeds WordDocument".into(),
        ));
    }
    let mut csw_bytes = [0u8; 2];
    shared.read_stream_range(&[WORD_DOCUMENT], csw_offset, &mut csw_bytes)?;
    let csw_new = u16::from_le_bytes(csw_bytes);
    // The FIB generation, cbRgFcLcb and FibRgCswNew are checked by the shared
    // protection classifier, which reports a shape it cannot prove as
    // EditProtection::Unknown; this reader only needs the complete FIB's
    // extent, which bounds fcMin below.
    let fib_extension_bytes = usize::from(csw_new)
        .checked_mul(2)
        .ok_or_else(|| Error::Limit("FIB FibRgCswNew size overflows usize".into()))?;
    let fib_extent = fib_len
        .checked_add(2)
        .and_then(|length| length.checked_add(fib_extension_bytes))
        .ok_or_else(|| Error::Limit("complete FIB size overflows usize".into()))?;
    if fib_extent > limits.max_fib_bytes {
        return Err(Error::Limit(format!(
            "complete FIB length {fib_extent} exceeds {}",
            limits.max_fib_bytes
        )));
    }
    if u64::try_from(fib_extent)
        .map_err(|_error| Error::Limit("complete FIB size does not fit u64".into()))?
        > word_len
    {
        return Err(Error::InvalidData(
            "FIB FibRgCswNew extension exceeds WordDocument".into(),
        ));
    }
    // The complete FIB, including cswNew and FibRgCswNew, which the shared
    // protection classifier reads.
    let mut data = try_zeroed(fib_extent, "DOC FIB")?;
    shared.read_stream_range(&[WORD_DOCUMENT], 0, &mut data)?;
    let mut pointers = Vec::new();
    pointers
        .try_reserve_exact(count)
        .map_err(|source| Error::Allocation {
            resource: "DOC FIB pointers",
            source,
        })?;
    for index in 0..count {
        let offset = FIB_POINTERS
            .checked_add(
                index
                    .checked_mul(8)
                    .ok_or_else(|| Error::Limit("FIB pointer offset overflows usize".into()))?,
            )
            .ok_or_else(|| Error::Limit("FIB pointer offset overflows usize".into()))?;
        let fc = u64::from(read_u32(&data, offset, "FIB pointer offset")?);
        let length = u64::from(read_u32(
            &data,
            offset
                .checked_add(4)
                .ok_or_else(|| Error::Limit("FIB pointer length offset overflows usize".into()))?,
            "FIB pointer length",
        )?);
        pointers.push(Pointer { offset: fc, length });
    }
    let ccp_text = read_u32(&data, FIB_CCP_TEXT, "FIB ccpText")?;
    let ccp_macro = read_u32(&data, FIB_CCP_MACRO, "FIB ccpMcr")?;
    let fc_min = read_u32(&data, FIB_FC_MIN, "FIB fcMin")?;
    let fc_mac = read_u32(&data, FIB_FC_MAC, "FIB fcMac")?;
    if fc_min > fc_mac {
        return Err(Error::InvalidData("FIB fcMin exceeds fcMac".into()));
    }
    let fib_extent_u64 = u64::try_from(fib_extent)
        .map_err(|_error| Error::Limit("complete FIB size does not fit u64".into()))?;
    if u64::from(fc_min) < fib_extent_u64 {
        return Err(Error::InvalidData(
            "FIB fcMin overlaps the complete FIB".into(),
        ));
    }
    if u64::from(fc_mac) > word_len {
        return Err(Error::InvalidData("FIB fcMac exceeds WordDocument".into()));
    }
    let table_name = if flags & FIB_FLAG_TABLE_1 != 0 {
        TABLE_1.to_string()
    } else {
        TABLE_0.to_string()
    };
    if !shared.exists(&[&table_name]) {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    Ok((
        table_name,
        Fib {
            flags,
            ccp_text,
            ccp_macro,
            fc_min,
            fc_mac,
            pointers,
            raw: data,
        },
    ))
}

fn reject_fib_policy(
    shared: &SharedOleFile,
    table_name: &str,
    fib: &Fib,
    limits: Limits,
) -> Result<EditProtection> {
    if fib.flags & (FIB_FLAG_ENCRYPTED | FIB_FLAG_OBFUSCATED) != 0 {
        return Err(Error::Refused(Refusal::Encrypted));
    }
    if fib.ccp_macro != 0 {
        return Err(Error::Refused(Refusal::Macro));
    }
    if fib
        .pointer(PLCFFLD_MOM)
        .is_some_and(|pointer| pointer.length != 0)
    {
        return Err(Error::Refused(Refusal::Field));
    }
    if fib
        .pointer(DGG_INFO)
        .is_some_and(|pointer| pointer.length != 0)
    {
        return Err(Error::Refused(Refusal::Drawing));
    }
    if fib
        .pointer(STTBFRMARK)
        .is_some_and(|pointer| pointer.length != 0)
    {
        return Err(Error::Refused(Refusal::Revision));
    }
    let (protection, revision_marking) =
        classify_source_protection(shared, table_name, fib, limits)?;
    // This owner publishes untracked text, so it refuses a document whose
    // revision marking is on, unless the document's own protection is active,
    // which an explicit capability must then authorize.
    if revision_marking && matches!(protection, EditProtection::None | EditProtection::Ranges) {
        return Err(Error::Refused(Refusal::Revision));
    }
    Ok(protection)
}

/// A source error carried through the shared protection classifier.
struct ClassifierError(Error);

impl From<PackageError> for ClassifierError {
    fn from(error: PackageError) -> Self {
        Self(Error::InvalidData(format!(
            "DOC protection metadata is invalid: {error}"
        )))
    }
}

impl From<Error> for ClassifierError {
    fn from(error: Error) -> Self {
        Self(error)
    }
}

/// Classifies protection with the shared MS-DOC classifier
/// ([`crate::parts::protection::classify_with`]), which [`Snapshot::protection`]
/// and the tracked-revision editor also use, reading only the DOP and, when a
/// range-protection pointer declares data, the table stream through this
/// owner's bounded readers. Also returns whether the DOP's `fRevMarking` is set.
///
/// [`Snapshot::protection`]: crate::package::property_set::Snapshot::protection
fn classify_source_protection(
    shared: &SharedOleFile,
    table_name: &str,
    fib: &Fib,
    limits: Limits,
) -> Result<(EditProtection, bool)> {
    let parsed_fib = FileInformationBlock::parse(&fib.raw)
        .map_err(|error| Error::InvalidData(format!("FIB protection view is invalid: {error}")))?;
    let mut revision_marking = false;
    let protection = classify_with(
        &parsed_fib,
        |offset, length| -> std::result::Result<Option<Vec<u8>>, ClassifierError> {
            let dop = read_table_range_within(
                shared,
                table_name,
                Pointer {
                    offset: u64::from(offset),
                    length: u64::from(length),
                },
                limits.max_table_bytes,
                "DOC DOP",
            )?;
            revision_marking = dop.as_ref().is_some_and(|dop| {
                dop.get(DOP_REVISION_MARKING_BYTE)
                    .is_some_and(|flags| flags & DOP_REVISION_MARKING != 0)
            });
            Ok(dop)
        },
        || -> std::result::Result<Vec<u8>, ClassifierError> {
            let table_length = shared.stream_len(&[table_name]).map_err(Error::from)?;
            if table_length > limits.max_table_bytes as u64 {
                return Err(Error::Limit(format!(
                    "protection table stream length {table_length} exceeds {}",
                    limits.max_table_bytes
                ))
                .into());
            }
            Ok(shared.open_stream(&[table_name]).map_err(Error::from)?)
        },
    )
    .map_err(|ClassifierError(error)| error)?;
    Ok((protection, revision_marking))
}

fn authorize_changed_source(source: &Package) -> Result<()> {
    match source.inner.protection {
        EditProtection::Unknown | EditProtection::Unrecognized => {
            return Err(Error::Refused(Refusal::UnknownProtection));
        },
        EditProtection::None => {},
        EditProtection::Document | EditProtection::Ranges | EditProtection::DocumentAndRanges
            if !source.inner.protection_policy.allows_protected_edits() =>
        {
            return Err(Error::Refused(Refusal::Protected));
        },
        EditProtection::Document | EditProtection::Ranges | EditProtection::DocumentAndRanges => {},
    }
    Ok(())
}

fn reject_container_components(shared: &SharedOleFile) -> Result<()> {
    let mut saw_word = false;
    let mut saw_table_0 = false;
    let mut saw_table_1 = false;
    for entry in shared.directory_entries() {
        let name = entry.name.to_ascii_lowercase();
        if entry.entry_type == STGTY_STREAM {
            saw_word |= name == WORD_DOCUMENT.to_ascii_lowercase();
            saw_table_0 |= name == TABLE_0.to_ascii_lowercase();
            saw_table_1 |= name == TABLE_1.to_ascii_lowercase();
        }
        if name == "_xmlsignatures" || name == "_signatures" || name.contains("signature") {
            return Err(Error::Refused(Refusal::Signed));
        }
        if name == "macros"
            || name == "vba"
            || name == "_vba_project"
            || name == "dir"
            || name == "project"
            || name == "projectwm"
        {
            return Err(Error::Refused(Refusal::Macro));
        }
        if name == "objectpool" || name == "msodatastore" {
            return Err(Error::Refused(Refusal::Drawing));
        }
        if entry.entry_type == STGTY_STORAGE
            && entry.entry_type != STGTY_ROOT
            && entry.children.iter().any(|child| {
                let child_name = child.name.to_ascii_lowercase();
                child_name == "vba" || child_name == "macros" || child_name.contains("signature")
            })
        {
            return Err(Error::Refused(Refusal::UnsupportedSource));
        }
    }
    if !saw_word || (!saw_table_0 && !saw_table_1) {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    Ok(())
}

fn parse_clx(
    data: &[u8],
    word_len: u64,
    ccp_text: u32,
    fc_min: u32,
    fc_mac: u32,
    limits: Limits,
) -> Result<Vec<Piece>> {
    if fc_min > fc_mac || u64::from(fc_mac) > word_len {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    if data.first() == Some(&1) {
        return Err(Error::Refused(Refusal::FastSave));
    }
    if data.first() != Some(&2) || data.len() < 5 {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    let size = usize::try_from(read_u32(data, 1, "CLX PlcPcd size")?)
        .map_err(|_error| Error::Limit("CLX PlcPcd size does not fit usize".into()))?;
    if size < 4 || size.checked_add(5) != Some(data.len()) || !(size - 4).is_multiple_of(12) {
        return Err(Error::InvalidData("CLX PlcPcd shape is invalid".into()));
    }
    let count = (size - 4) / 12;
    if count == 0 || count > limits.max_pieces {
        return Err(Error::Limit(format!(
            "CLX piece count {count} exceeds {}",
            limits.max_pieces
        )));
    }
    let cp_base: usize = 5;
    let pcd_base = cp_base
        .checked_add(
            (count + 1)
                .checked_mul(4)
                .ok_or_else(|| Error::Limit("CLX CP array size overflows usize".into()))?,
        )
        .ok_or_else(|| Error::Limit("CLX PCD offset overflows usize".into()))?;
    let mut pieces = Vec::new();
    pieces
        .try_reserve_exact(count)
        .map_err(|source| Error::Allocation {
            resource: "DOC CLX pieces",
            source,
        })?;
    let mut previous_fc_end = 0_u64;
    for index in 0..count {
        let cp_offset = cp_base
            .checked_add(
                index
                    .checked_mul(4)
                    .ok_or_else(|| Error::Limit("CLX CP offset overflows usize".into()))?,
            )
            .ok_or_else(|| Error::Limit("CLX CP offset overflows usize".into()))?;
        let start = read_u32(data, cp_offset, "CLX CP start")?;
        let end = read_u32(
            data,
            cp_offset
                .checked_add(4)
                .ok_or_else(|| Error::Limit("CLX CP end offset overflows usize".into()))?,
            "CLX CP end",
        )?;
        if start >= end
            || (index == 0 && start != 0)
            || pieces
                .last()
                .is_some_and(|piece: &Piece| piece.cp_end != start)
        {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        let pcd_offset = pcd_base
            .checked_add(
                index
                    .checked_mul(8)
                    .ok_or_else(|| Error::Limit("CLX PCD offset overflows usize".into()))?,
            )
            .ok_or_else(|| Error::Limit("CLX PCD offset overflows usize".into()))?;
        let raw = read_u32(
            data,
            pcd_offset
                .checked_add(2)
                .ok_or_else(|| Error::Limit("CLX FC offset overflows usize".into()))?,
            "CLX FC",
        )?;
        if raw & 0x8000_0000 != 0 {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        let unicode = raw & 0x4000_0000 == 0;
        let encoded_fc = raw & 0x3FFF_FFFF;
        if unicode && encoded_fc & 1 != 0 {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        if !unicode && encoded_fc & 1 != 0 {
            return Err(Error::Refused(Refusal::CompressedPiece));
        }
        let fc = if unicode {
            u64::from(encoded_fc)
        } else {
            u64::from(encoded_fc / 2)
        };
        let prm = read_u16(
            data,
            pcd_offset
                .checked_add(6)
                .ok_or_else(|| Error::Limit("CLX PRM offset overflows usize".into()))?,
            "CLX PRM",
        )?;
        if prm != 0 {
            return Err(Error::Refused(Refusal::Prm));
        }
        let cp_len = u64::from(end - start);
        let byte_len = cp_len
            .checked_mul(if unicode { 2 } else { 1 })
            .ok_or_else(|| Error::Limit("CLX piece byte length overflows u64".into()))?;
        let fc_end = fc
            .checked_add(byte_len)
            .ok_or_else(|| Error::Limit("CLX piece FC range overflows u64".into()))?;
        if fc < u64::from(fc_min)
            || fc_end > u64::from(fc_mac)
            || fc_end > word_len
            || (index != 0 && fc < previous_fc_end)
        {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        previous_fc_end = fc_end;
        pieces.push(Piece {
            cp_start: start,
            cp_end: end,
            fc,
            unicode,
        });
    }
    if ccp_text > pieces.last().map_or(0, |piece| piece.cp_end) {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    Ok(pieces)
}

fn resolve_paragraph(
    shared: &SharedOleFile,
    layout: &Layout,
    position: Position,
    limits: Limits,
) -> Result<ResolvedParagraph> {
    let target = position.get();
    let mut paragraph_index = 0usize;
    let mut prefix_units = 0usize;
    let mut pending: Vec<u16> = Vec::new();
    let mut pending_bytes: Vec<u8> = Vec::new();
    let mut pending_start_cp = 0_u32;
    let mut pending_piece = usize::MAX;
    let scan_chunk_units = limits.max_prefix_units.min(SCAN_CHUNK_UNITS);
    let scan_chunk_bytes = scan_chunk_units
        .checked_mul(2)
        .ok_or_else(|| Error::Limit("DOC scan chunk byte length overflows usize".into()))?;
    let mut bytes = try_zeroed(scan_chunk_bytes, "DOC paragraph scan chunk")?;
    for (piece_index, piece) in layout.pieces.iter().enumerate() {
        let start = piece.cp_start;
        let end = piece.cp_end.min(layout.ccp_text);
        if start >= end {
            continue;
        }
        if !piece.unicode {
            return Err(Error::Refused(Refusal::CompressedPiece));
        }
        let mut cp = start;
        while cp < end {
            let piece_remaining = usize::try_from(end - cp)
                .map_err(|_error| Error::Limit("DOC piece CP range does not fit usize".into()))?;
            let prefix_remaining = limits
                .max_prefix_units
                .checked_sub(prefix_units)
                .ok_or_else(|| Error::Limit("DOC paragraph-prefix count overflows usize".into()))?;
            if prefix_remaining == 0 {
                return Err(Error::Limit(format!(
                    "paragraph-prefix units exceed {}",
                    limits.max_prefix_units
                )));
            }
            let count = piece_remaining.min(prefix_remaining).min(scan_chunk_units);
            let byte_len = count.checked_mul(2).ok_or_else(|| {
                Error::Limit("DOC Unicode scan chunk byte length overflows usize".into())
            })?;
            let fc = piece
                .fc
                .checked_add(
                    u64::from(cp - piece.cp_start)
                        .checked_mul(2)
                        .ok_or_else(|| Error::Limit("DOC piece FC offset overflows u64".into()))?,
                )
                .ok_or_else(|| Error::Limit("DOC piece FC offset overflows u64".into()))?;
            shared.read_stream_range(&[WORD_DOCUMENT], fc, &mut bytes[..byte_len])?;
            prefix_units = prefix_units
                .checked_add(count)
                .ok_or_else(|| Error::Limit("DOC paragraph-prefix count overflows usize".into()))?;
            for (unit_offset, unit_bytes) in bytes[..byte_len].as_chunks::<2>().0.iter().enumerate()
            {
                let cp = cp
                    .checked_add(u32::try_from(unit_offset).map_err(|_error| {
                        Error::Limit("DOC paragraph CP offset does not fit u32".into())
                    })?)
                    .ok_or_else(|| Error::Limit("DOC paragraph CP overflows u32".into()))?;
                let unit = u16::from_le_bytes([unit_bytes[0], unit_bytes[1]]);
                if pending.is_empty() {
                    pending_start_cp = cp;
                    pending_piece = piece_index;
                }
                reserve_pending(&mut pending, &mut pending_bytes, limits.max_prefix_units)?;
                pending.push(unit);
                pending_bytes.extend_from_slice(unit_bytes);
                if unit != 0x000D {
                    continue;
                }
                if paragraph_index == target {
                    if pending_piece != piece_index {
                        return Err(Error::Refused(Refusal::CrossPiece));
                    }
                    if pending.len() <= 1 {
                        return Err(Error::Refused(Refusal::EmptyParagraph));
                    }
                    let content = &pending[..pending.len() - 1];
                    if content.iter().any(|&value| is_structural_unit(value)) {
                        return Err(Error::Refused(Refusal::StructuralContent));
                    }
                    let text = decode_utf16(content)?;
                    let payload_len = content.len().checked_mul(2).ok_or_else(|| {
                        Error::Limit("DOC paragraph byte length overflows usize".into())
                    })?;
                    let expected = try_arc_bytes(
                        pending_bytes.get(..payload_len).ok_or_else(|| {
                            Error::InvalidData("DOC paragraph bytes are truncated".into())
                        })?,
                        "DOC selected paragraph bytes",
                    )?;
                    let fc = piece
                        .fc
                        .checked_add(
                            u64::from(pending_start_cp - piece.cp_start)
                                .checked_mul(2)
                                .ok_or_else(|| {
                                    Error::Limit("DOC paragraph FC offset overflows u64".into())
                                })?,
                        )
                        .ok_or_else(|| {
                            Error::Limit("DOC paragraph FC offset overflows u64".into())
                        })?;
                    return Ok(ResolvedParagraph {
                        position,
                        cp_start: pending_start_cp,
                        cp_end: cp,
                        fc,
                        expected,
                        text,
                    });
                }
                paragraph_index = paragraph_index
                    .checked_add(1)
                    .ok_or_else(|| Error::Limit("DOC paragraph index overflows usize".into()))?;
                pending.clear();
                pending_bytes.clear();
                pending_piece = usize::MAX;
            }
            cp = cp
                .checked_add(u32::try_from(count).map_err(|_error| {
                    Error::Limit("DOC paragraph CP offset does not fit u32".into())
                })?)
                .ok_or_else(|| Error::Limit("DOC paragraph CP overflows u32".into()))?;
        }
        if !pending.is_empty() && paragraph_index == target {
            return Err(Error::Refused(Refusal::CrossPiece));
        }
    }
    Err(Error::Refused(Refusal::ParagraphNotFound))
}

fn reject_selected_property_dependencies(
    shared: &SharedOleFile,
    layout: &Layout,
    paragraph: &ResolvedParagraph,
    limits: Limits,
) -> Result<()> {
    // DOP and STTBFRMark are checked during open.  The FKP check below covers
    // revision SPRMs attached only to the selected physical character range.
    for index in [PLCFBTE_CHPX, PLCFBTE_PAPX] {
        let Some(pointer) = read_pointer_from_layout(layout, index)? else {
            continue;
        };
        if pointer.length == 0 {
            continue;
        }
        if pointer.length > limits.max_table_bytes as u64 {
            return Err(Error::Limit(format!(
                "FKP BTE length {} exceeds {}",
                pointer.length, limits.max_table_bytes
            )));
        }
        let bte = read_table_range(
            shared,
            &layout.table_name,
            pointer,
            limits.max_table_bytes,
            "FKP BTE",
        )?;
        let (fcs, pages) = parse_bte(&bte)?;
        for (range, page_number) in fcs.windows(2).zip(pages) {
            let selected_start = paragraph.fc;
            let selected_end = paragraph
                .fc
                .checked_add(paragraph.expected.len() as u64)
                .ok_or_else(|| Error::Limit("selected DOC FC range overflows u64".into()))?;
            if u64::from(range[1]) <= selected_start || u64::from(range[0]) >= selected_end {
                continue;
            }
            let page_offset = u64::from(page_number & FKP_PAGE_MASK)
                .checked_mul(FKP_PAGE_BYTES as u64)
                .ok_or_else(|| Error::Limit("DOC FKP page offset overflows u64".into()))?;
            let mut page = try_zeroed(FKP_PAGE_BYTES, "DOC FKP page")?;
            shared.read_stream_range(&[WORD_DOCUMENT], page_offset, &mut page)?;
            if page[511] as usize == 0 || page[511] as usize > MAX_FKP_RUNS {
                return Err(Error::Refused(Refusal::AmbiguousTopology));
            }
            let chpx = index == PLCFBTE_CHPX;
            if fkp_has_sprm(&page, chpx, selected_start, selected_end, |sprm| {
                is_revision_opcode(sprm.opcode)
            })? {
                return Err(Error::Refused(Refusal::Revision));
            }
            // Text formatted as a special character is a placeholder (a symbol
            // or a custom note mark): new text written over it would still
            // display as the special character.
            if chpx
                && fkp_has_sprm(
                    &page,
                    chpx,
                    selected_start,
                    selected_end,
                    Sprm::marks_special_character,
                )?
            {
                return Err(Error::Refused(Refusal::StructuralContent));
            }
        }
    }
    Ok(())
}

fn read_pointer_from_layout(layout: &Layout, index: usize) -> Result<Option<Pointer>> {
    match index {
        PLCFBTE_CHPX => Ok(layout.chpx),
        PLCFBTE_PAPX => Ok(layout.papx),
        _ => Ok(None),
    }
}

/// Whether a run of the FKP `page` that overlaps `selected_start..selected_end`
/// carries a property modifier matching `matches`.
fn fkp_has_sprm(
    page: &[u8],
    chpx: bool,
    selected_start: u64,
    selected_end: u64,
    matches: impl Fn(&Sprm) -> bool,
) -> Result<bool> {
    let run_count = page
        .get(511)
        .copied()
        .map(usize::from)
        .ok_or_else(|| Error::InvalidData("DOC FKP page is truncated".into()))?;
    if run_count == 0 || run_count > MAX_FKP_RUNS {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    let bx_size = if chpx { 1 } else { 13 };
    let bx_offset = (run_count + 1)
        .checked_mul(4)
        .ok_or_else(|| Error::Limit("DOC FKP BX offset overflows usize".into()))?;
    let bx_end = bx_offset
        .checked_add(
            run_count
                .checked_mul(bx_size)
                .ok_or_else(|| Error::Limit("DOC FKP BX range overflows usize".into()))?,
        )
        .ok_or_else(|| Error::Limit("DOC FKP BX range overflows usize".into()))?;
    if bx_end > page.len() {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    for index in 0..run_count {
        let fc_start = u64::from(read_u32(page, index * 4, "DOC FKP FC")?);
        let fc_end = u64::from(read_u32(page, (index + 1) * 4, "DOC FKP FC")?);
        if fc_start >= fc_end {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        if fc_end <= selected_start || fc_start >= selected_end {
            continue;
        }
        let bx = usize::from(page[bx_offset + index * bx_size]);
        if bx == 0 {
            continue;
        }
        let property_offset = bx
            .checked_mul(2)
            .ok_or_else(|| Error::Limit("DOC FKP property offset overflows usize".into()))?;
        if property_offset + 1 >= page.len() {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        let first = usize::from(page[property_offset]);
        let (start, byte_count) = if chpx {
            (
                property_offset
                    .checked_add(1)
                    .ok_or_else(|| Error::Limit("DOC FKP property start overflows usize".into()))?,
                first,
            )
        } else if first == 0 {
            (
                property_offset.checked_add(2).ok_or_else(|| {
                    Error::Limit("DOC PAPX property start overflows usize".into())
                })?,
                usize::from(page[property_offset + 1])
                    .checked_mul(2)
                    .ok_or_else(|| {
                        Error::Limit("DOC PAPX property length overflows usize".into())
                    })?,
            )
        } else {
            (
                property_offset.checked_add(1).ok_or_else(|| {
                    Error::Limit("DOC PAPX property start overflows usize".into())
                })?,
                first
                    .checked_mul(2)
                    .and_then(|value| value.checked_sub(1))
                    .ok_or_else(|| {
                        Error::Limit("DOC PAPX property length overflows usize".into())
                    })?,
            )
        };
        let end = start
            .checked_add(byte_count)
            .ok_or_else(|| Error::Limit("DOC FKP property end overflows usize".into()))?;
        if end > page.len().saturating_sub(1) {
            return Err(Error::Refused(Refusal::AmbiguousTopology));
        }
        let mut grpprl = &page[start..end];
        if !chpx && !grpprl.is_empty() {
            if grpprl.len() < 2 {
                return Err(Error::Refused(Refusal::AmbiguousTopology));
            }
            grpprl = &grpprl[2..];
        }
        let sprms =
            parse_sprms(grpprl).map_err(|_error| Error::Refused(Refusal::AmbiguousTopology))?;
        if sprms.iter().any(&matches) {
            return Ok(true);
        }
    }
    Ok(false)
}

fn is_revision_opcode(opcode: u16) -> bool {
    matches!(
        opcode,
        ops::SPRM_C_F_RMARK_DEL
            | ops::SPRM_C_F_RMARK
            | ops::SPRM_C_IBST_RMARK
            | ops::SPRM_C_DTTM_RMARK
            | ops::SPRM_C_IDSL_RMARK
            | ops::SPRM_C_RSID_PROP
            | ops::SPRM_C_RSID_TEXT
            | ops::SPRM_C_RSID_RM_DEL
            | ops::SPRM_C_PROP_RMARK
            | ops::SPRM_C_PROP_RMARK_CURRENT
            | ops::SPRM_C_IBST_RMARK_DEL
            | ops::SPRM_C_DTTM_RMARK_DEL
            | ops::SPRM_C_IDSL_RMARK_DEL
            | ops::SPRM_C_WALL
            | ops::SPRM_P_PROP_RMARK
            | ops::SPRM_P_WALL
            | ops::SPRM_P_RSID
            | ops::SPRM_P_PROP_RMARK90
            | ops::SPRM_P_PROP_RMARK_CURRENT
            | ops::SPRM_T_PROP_RMARK
            | ops::SPRM_T_WALL
            | ops::SPRM_T_RSID
    )
}

fn parse_bte(data: &[u8]) -> Result<(Vec<u32>, Vec<u32>)> {
    if data.len() < 12 || !(data.len() - 4).is_multiple_of(8) {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    let count = (data.len() - 4) / 8;
    let mut fcs = Vec::new();
    fcs.try_reserve_exact(count + 1)
        .map_err(|source| Error::Allocation {
            resource: "DOC FKP FC boundaries",
            source,
        })?;
    let mut pages = Vec::new();
    pages
        .try_reserve_exact(count)
        .map_err(|source| Error::Allocation {
            resource: "DOC FKP page numbers",
            source,
        })?;
    for index in 0..=count {
        fcs.push(read_u32(data, index * 4, "FKP FC boundary")?);
    }
    for index in 0..count {
        pages.push(read_u32(data, (count + 1) * 4 + index * 4, "FKP page")? & FKP_PAGE_MASK);
    }
    if fcs.windows(2).any(|pair| pair[0] >= pair[1]) || pages.contains(&0) {
        return Err(Error::Refused(Refusal::AmbiguousTopology));
    }
    Ok((fcs, pages))
}

fn read_table_range(
    shared: &SharedOleFile,
    table_name: &str,
    pointer: Pointer,
    maximum: usize,
    resource: &'static str,
) -> Result<Vec<u8>> {
    let length = usize::try_from(pointer.length)
        .map_err(|_error| Error::Limit(format!("{resource} length does not fit usize")))?;
    if length > maximum {
        return Err(Error::Limit(format!(
            "{resource} length {length} exceeds {maximum}"
        )));
    }
    let mut data = try_zeroed(length, resource)?;
    shared.read_stream_range(&[table_name], pointer.offset, &mut data)?;
    Ok(data)
}

/// Like [`read_table_range`], but returns `None` when the range does not lie
/// inside the table stream, which the protection classifier reports itself.
fn read_table_range_within(
    shared: &SharedOleFile,
    table_name: &str,
    pointer: Pointer,
    maximum: usize,
    resource: &'static str,
) -> Result<Option<Vec<u8>>> {
    let table_length = shared.stream_len(&[table_name])?;
    if pointer
        .offset
        .checked_add(pointer.length)
        .is_none_or(|end| end > table_length)
    {
        return Ok(None);
    }
    read_table_range(shared, table_name, pointer, maximum, resource).map(Some)
}

fn ensure_source_identity(
    source: &Arc<dyn ReadAt>,
    expected_version: SourceVersion,
    expected_length: u64,
) -> Result<()> {
    let observed = source.version()?;
    if observed != expected_version {
        return Err(Error::Overlay(OverlayError::SourceChanged {
            expected: expected_version,
            observed,
        }));
    }
    let length = source.len()?;
    if length != expected_length {
        return Err(Error::Overlay(OverlayError::Unavailable {
            reason: format!("source length changed from {expected_length} to {length}"),
        }));
    }
    let observed = source.version()?;
    if observed != expected_version {
        return Err(Error::Overlay(OverlayError::SourceChanged {
            expected: expected_version,
            observed,
        }));
    }
    Ok(())
}

fn identity_fingerprint(shared: &SharedOleFile, limits: Limits) -> Result<ArtifactFingerprint> {
    let plan = shared.plan_same_length_stream_splices(Vec::new(), limits.splice_limits)?;
    Ok(plan.source_fingerprint())
}

/// Reports a structural CFB failure of the retained index parse as a source
/// identity change when the artifact moved after the opening scan.
///
/// The opening identity call's confirming scan used to be the first observation
/// to re-read a mutated CFB allocation table, so a caller whose own writer
/// changed the artifact under this open was told `SourceFingerprintChanged`.
/// With that scan gone the next reader of those bytes is this index parse,
/// which would report `CorruptedFile` and blame the file for damage the caller
/// did.
///
/// The relocation is deliberately narrow.
///
/// * It runs only on **this** parse's error, and the scoping — not the digest
///   — is what keeps it there.  The composed reopen inside an identity call
///   keeps its own `Overlay(Ole(..))` at every ordinal, including the ordinals
///   where a mutation landed after that call's planning scan and the digest
///   therefore *has* moved: reporting the movement there would invert rows
///   the admission gate pins, because the reopen's own failure is the earlier
///   and more specific observation.
/// * It runs only for the CFB errors that describe the artifact's
///   *structure*.  A limit refusal, an I/O failure, an allocation failure and
///   an already-typed `SourceChanged` keep their own error exactly.
/// * It upgrades only on positive proof.  The digest is recomputed and must
///   differ from the one captured at the opening scan; if the recomputation
///   itself fails, or the artifact is unchanged, the original structural error
///   stands.
fn relocate_structural_cfb_error(
    first_shared: &SharedOleFile,
    opening_fingerprint: ArtifactFingerprint,
    error: OleError,
) -> Error {
    if !is_structural_cfb_error(&error) {
        return Error::Ole(error);
    }
    // A reopen-free digest: `caller_bracketed_identity_fingerprint` and
    // `plan_same_length_stream_splices` would both reopen the composed
    // candidate over the same damaged allocation table and fail with a third,
    // unrelated error instead of reporting whether the bytes moved.
    match first_shared.unbracketed_source_fingerprint() {
        Ok(observed) if observed != opening_fingerprint => {
            Error::Overlay(OverlayError::SourceFingerprintChanged {
                expected: opening_fingerprint,
                observed,
            })
        },
        _ => Error::Ole(error),
    }
}

/// True for the CFB failures that describe the artifact's structure, and so
/// may have been caused by a mutation of the artifact under this open.
const fn is_structural_cfb_error(error: &OleError) -> bool {
    match error {
        OleError::InvalidFormat(_)
        | OleError::InvalidData(_)
        | OleError::NotOleFile
        | OleError::CorruptedFile(_) => true,
        OleError::Io(_)
        | OleError::Allocation { .. }
        | OleError::Committed { .. }
        | OleError::LimitExceeded { .. }
        | OleError::InvalidLimit { .. }
        | OleError::StreamNotFound
        | OleError::SourceChanged { .. } => false,
    }
}

fn reserve_pending(
    pending: &mut Vec<u16>,
    pending_bytes: &mut Vec<u8>,
    maximum_units: usize,
) -> Result<()> {
    if pending.len() >= maximum_units {
        return Err(Error::Limit(format!(
            "pending paragraph units exceed {maximum_units}"
        )));
    }
    let required_units = pending
        .len()
        .checked_add(1)
        .ok_or_else(|| Error::Limit("pending paragraph unit length overflows usize".into()))?;
    let required_bytes = required_units
        .checked_mul(2)
        .ok_or_else(|| Error::Limit("pending paragraph byte length overflows usize".into()))?;
    if pending.capacity() >= required_units && pending_bytes.capacity() >= required_bytes {
        return Ok(());
    }

    // Reserve a geometric target so a long paragraph copies its accumulated
    // units only O(log n) times.  The target is always capped by the caller's
    // finite unit limit, and both representations grow toward the same bound.
    let mut target_units = required_units;
    if pending.capacity() < required_units {
        target_units = target_units.max(pending.capacity().checked_mul(2).unwrap_or(usize::MAX));
    }
    let byte_capacity_units = pending_bytes.capacity() / 2;
    if byte_capacity_units < required_units {
        target_units = target_units.max(byte_capacity_units.checked_mul(2).unwrap_or(usize::MAX));
    }
    target_units = target_units.min(maximum_units);
    if target_units < required_units {
        return Err(Error::Limit(format!(
            "pending paragraph units exceed {maximum_units}"
        )));
    }

    if pending.capacity() < target_units {
        let additional_units = target_units - pending.capacity();
        pending
            .try_reserve_exact(additional_units)
            .map_err(|source| Error::Allocation {
                resource: "DOC pending paragraph units",
                source,
            })?;
    }
    let target_bytes = target_units
        .checked_mul(2)
        .ok_or_else(|| Error::Limit("pending paragraph byte growth overflows usize".into()))?;
    if pending_bytes.capacity() < target_bytes {
        let additional_bytes = target_bytes - pending_bytes.capacity();
        pending_bytes
            .try_reserve_exact(additional_bytes)
            .map_err(|source| Error::Allocation {
                resource: "DOC pending paragraph bytes",
                source,
            })?;
    }
    Ok(())
}

fn try_zeroed(length: usize, resource: &'static str) -> Result<Vec<u8>> {
    let mut data = Vec::new();
    data.try_reserve_exact(length)
        .map_err(|source| Error::Allocation { resource, source })?;
    data.resize(length, 0);
    Ok(data)
}

fn read_u16(data: &[u8], offset: usize, resource: &'static str) -> Result<u16> {
    let bytes = data
        .get(
            offset
                ..offset
                    .checked_add(2)
                    .ok_or_else(|| Error::Limit(format!("{resource} offset overflows")))?,
        )
        .ok_or_else(|| Error::InvalidData(format!("{resource} is truncated")))?;
    Ok(u16::from_le_bytes([bytes[0], bytes[1]]))
}

fn read_u32(data: &[u8], offset: usize, resource: &'static str) -> Result<u32> {
    let bytes = data
        .get(
            offset
                ..offset
                    .checked_add(4)
                    .ok_or_else(|| Error::Limit(format!("{resource} offset overflows")))?,
        )
        .ok_or_else(|| Error::InvalidData(format!("{resource} is truncated")))?;
    Ok(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

fn encode_utf16_le(value: &str) -> Result<Vec<u8>> {
    let units = value.encode_utf16().count();
    let bytes = units
        .checked_mul(2)
        .ok_or_else(|| Error::Limit("UTF-16 replacement size overflows usize".into()))?;
    let mut output = Vec::new();
    output
        .try_reserve_exact(bytes)
        .map_err(|source| Error::Allocation {
            resource: "DOC UTF-16 replacement",
            source,
        })?;
    for unit in value.encode_utf16() {
        output.extend_from_slice(&unit.to_le_bytes());
    }
    Ok(output)
}

fn decode_utf16(units: &[u16]) -> Result<String> {
    let capacity = units
        .len()
        .checked_mul(3)
        .ok_or_else(|| Error::Limit("UTF-16 paragraph size overflows usize".into()))?;
    let mut output = String::new();
    output
        .try_reserve_exact(capacity)
        .map_err(|source| Error::Allocation {
            resource: "DOC decoded paragraph text",
            source,
        })?;
    for decoded in char::decode_utf16(units.iter().copied()) {
        let character = decoded.map_err(|_error| {
            Error::InvalidData("selected DOC paragraph is not valid UTF-16".into())
        })?;
        output.push(character);
    }
    Ok(output)
}

fn try_arc_bytes(bytes: &[u8], resource: &'static str) -> Result<Arc<[u8]>> {
    let mut owned = Vec::new();
    owned
        .try_reserve_exact(bytes.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    owned.extend_from_slice(bytes);
    Ok(Arc::from(owned))
}

fn is_structural_unit(value: u16) -> bool {
    (value < 0x0020 && value != 0x0009) || value == 0xFFFC
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::expect_used,
        clippy::unwrap_used,
        reason = "unit-test fixtures use contextual fail-fast assertions"
    )]

    use super::*;
    use litchi_ole_common::object::{
        Edit as ObjectEditor, OpenOptions as ObjectOpenOptions, Package as ObjectPackage, Targets,
    };
    use std::sync::{
        Mutex,
        atomic::{AtomicBool, AtomicU64, AtomicUsize, Ordering},
    };

    /// A `test-data/ole/doc` fixture as checked in.
    fn fixture(name: &str) -> Vec<u8> {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/doc")
            .join(name);
        std::fs::read(path).expect("DOC fixture")
    }

    fn object_editor(bytes: &[u8]) -> ObjectEditor {
        ObjectPackage::open_with_options(
            bytes.to_vec(),
            ObjectOpenOptions::new()
                .targets(Targets::default())
                .limits(crate::tracked_revision::Limits::default()),
        )
        .and_then(|package| package.edit())
        .expect("fixture object editor")
    }

    /// `bytes` with its `WordDocument` and selected table stream edited.
    fn with_streams(bytes: &[u8], edit: impl FnOnce(&mut Vec<u8>, &mut Vec<u8>)) -> Vec<u8> {
        edit_streams(object_editor(bytes), edit)
    }

    /// The package opened in `package` with its `WordDocument` and selected
    /// table stream edited.
    fn edit_streams(
        mut package: ObjectEditor,
        edit: impl FnOnce(&mut Vec<u8>, &mut Vec<u8>),
    ) -> Vec<u8> {
        let word_path = [WORD_DOCUMENT.to_string()];
        let mut word = package.stream(&word_path).expect("WordDocument").to_vec();
        let flags = u16::from_le_bytes([word[FIB_FLAGS], word[FIB_FLAGS + 1]]);
        let table_path = [if flags & FIB_FLAG_TABLE_1 != 0 {
            TABLE_1
        } else {
            TABLE_0
        }
        .to_string()];
        let mut table = package.stream(&table_path).expect("table stream").to_vec();
        edit(&mut word, &mut table);
        package.put_stream(&word_path, word).expect("WordDocument");
        package
            .put_stream(&table_path, table)
            .expect("table stream");
        crate::package::object_edit_bytes(&package).expect("fixture publication")
    }

    /// The table-stream range of the DOP (FIB pointer 31).
    fn dop_range(word: &[u8]) -> std::ops::Range<usize> {
        let pointer = FIB_POINTERS + 31 * 8;
        let offset = u32::from_le_bytes(word[pointer..pointer + 4].try_into().unwrap());
        let length = u32::from_le_bytes(word[pointer + 4..pointer + 8].try_into().unwrap());
        offset as usize..offset as usize + length as usize
    }

    /// The fixture `name` with its DOP edited.
    fn with_dop(name: &str, edit: impl FnOnce(&mut [u8])) -> Vec<u8> {
        with_streams(&fixture(name), |word, table| {
            edit(&mut table[dop_range(word)]);
        })
    }

    #[test]
    fn utf16_replacement_preserves_surrogate_units() {
        let encoded = encode_utf16_le("a😀").expect("UTF-16 replacement");
        assert_eq!(encoded.len(), 6);
        assert_eq!(u16::from_le_bytes([encoded[2], encoded[3]]), 0xD83D);
        assert_eq!(u16::from_le_bytes([encoded[4], encoded[5]]), 0xDE00);
    }

    #[test]
    fn structural_units_are_closed() {
        assert!(is_structural_unit(0x0013));
        assert!(is_structural_unit(0xFFFC));
        assert!(!is_structural_unit(0x0009));
    }

    #[test]
    fn pending_capacity_grows_geometrically_and_stays_bounded() {
        const MAXIMUM_UNITS: usize = 1 << 16;
        let mut pending = Vec::new();
        let mut pending_bytes = Vec::new();
        let mut previous_capacity = 0;
        let mut growth_count = 0;
        for _ in 0..MAXIMUM_UNITS {
            reserve_pending(&mut pending, &mut pending_bytes, MAXIMUM_UNITS)
                .expect("bounded pending capacity");
            let capacity = pending.capacity();
            if capacity != previous_capacity {
                if previous_capacity != 0 {
                    assert!(capacity >= previous_capacity.saturating_mul(2));
                }
                growth_count += 1;
                previous_capacity = capacity;
            }
            pending.push(0);
            pending_bytes.extend_from_slice(&[0, 0]);
        }
        assert_eq!(pending.len(), MAXIMUM_UNITS);
        assert_eq!(pending_bytes.len(), MAXIMUM_UNITS * 2);
        assert!(growth_count <= 32);
    }

    #[test]
    fn ordinary_fixture_has_a_source_backed_paragraph() {
        let bytes = fixture("documentProperties.doc");
        let source = Package::from_bytes(bytes).expect("source-backed DOC fixture");
        let paragraph = source.paragraph(Position::new(0)).expect("first paragraph");
        assert!(!paragraph.text().is_empty());
    }

    #[test]
    fn adopted_shared_owner_matches_an_owned_byte_open() {
        let bytes = fixture("documentProperties.doc");
        let opened = Package::from_bytes(bytes.clone()).expect("owned DOC open");
        let ole = litchi_cfb::OleFile::open(
            io::Cursor::new(bytes.clone()),
            litchi_cfb::OleFileLimits::default(),
        )
        .unwrap();
        let shared = Arc::new(
            SharedOleFile::from_owned_ole_file(
                ole,
                SourceVersion::new(0x0D0C_0001, 0),
                SharedOleFileLimits::default(),
            )
            .unwrap(),
        );
        let adopted = Package::from_shared(Arc::clone(&shared)).expect("adopted DOC open");
        assert!(Arc::ptr_eq(&adopted.inner.shared, &shared));
        assert_eq!(adopted.fingerprint(), opened.fingerprint());
        assert_eq!(adopted.len(), opened.len());
        assert_eq!(
            adopted.paragraph(Position::new(0)).unwrap().text(),
            opened.paragraph(Position::new(0)).unwrap().text()
        );

        // A caller-supplied positional source still takes the second index.
        let counter = Arc::new(CountingSource::new(&bytes));
        let counted: Arc<dyn ReadAt> = counter.clone();
        let first = Arc::new(SharedOleFile::open(counted, SharedOleFileLimits::default()).unwrap());
        assert!(!first.is_owned_immutable());
        let generic = Package::from_shared(Arc::clone(&first)).expect("generic DOC adopt");
        assert!(!Arc::ptr_eq(&generic.inner.shared, &first));
        assert_eq!(generic.fingerprint(), opened.fingerprint());

        let limited = OpenOptions::new(Limits {
            max_input_bytes: 1,
            ..Limits::default()
        });
        assert!(matches!(
            Package::from_shared_with_options_and_policy(
                shared,
                limited,
                ProtectionPolicy::default()
            ),
            Err(Error::Limit(_))
        ));
    }

    const fn assert_send_sync<T: Send + Sync>() {}
    // The unified `Doc` handle retains these owners behind an `Arc`, so they
    // must stay thread-safe.
    const _: () = {
        assert_send_sync::<Package>();
        assert_send_sync::<crate::body_text::Snapshot>();
        assert_send_sync::<crate::Document>();
    };

    #[test]
    fn owned_bytes_open_reuses_the_validated_cfb_index() {
        let bytes = fixture("documentProperties.doc");

        let generic_counter = Arc::new(CountingSource::new(&bytes));
        let generic_source: Arc<dyn ReadAt> = generic_counter.clone();
        Package::open(generic_source).expect("generic source-backed DOC fixture");
        let generic_reads = generic_counter.total_bytes.load(Ordering::SeqCst);

        let owned_counter = Arc::new(CountingSource::new(&bytes));
        let owned_source: Arc<dyn ReadAt> = owned_counter.clone();
        Package::open_owned_source(owned_source, OpenOptions::default())
            .expect("owned source-backed DOC fixture");
        let owned_reads = owned_counter.total_bytes.load(Ordering::SeqCst);

        assert!(
            owned_reads < generic_reads,
            "owned opening should avoid the second CFB parse: owned={owned_reads}, generic={generic_reads}"
        );
    }

    #[test]
    fn fixture_replacement_is_reversible_and_same_width() {
        let bytes = fixture("documentProperties.doc");
        let source = Package::from_bytes_with_policy(bytes, fixture_edit_policy())
            .expect("source-backed DOC fixture");
        let original_fingerprint = source.fingerprint();
        let mut transaction = source
            .edit_paragraph(Position::new(0))
            .expect("first paragraph");
        let original = transaction.text().expect("resolve paragraph").to_owned();
        let mut replacement = original.clone();
        if let Some((offset, character)) = original
            .char_indices()
            .find(|(_, value)| value.is_ascii_alphabetic())
        {
            let next = if character == 'a' { 'b' } else { 'a' };
            replacement.replace_range(offset..offset + character.len_utf8(), &next.to_string());
        } else {
            return;
        }
        transaction
            .set_text(replacement.clone())
            .expect("same UTF-16 width");
        let commit = transaction.commit().expect("source-backed commit");
        assert!(!commit.patch().is_noop());
        assert_eq!(
            commit.package().paragraph(Position::new(0)).unwrap().text(),
            replacement
        );
        let restored = commit
            .package()
            .apply_paragraph(&commit.patch().inverse())
            .expect("inverse")
            .into_package();
        assert_eq!(restored.fingerprint(), original_fingerprint);
        assert_eq!(
            restored.paragraph(Position::new(0)).unwrap().text(),
            original
        );
    }

    #[test]
    fn exact_noop_keeps_snapshot_and_artifact_identity() {
        let bytes = fixture("documentProperties.doc");
        let original = bytes.clone();
        let source = Package::from_bytes(bytes).expect("source-backed DOC fixture");
        let commit = source
            .edit_paragraph(Position::new(0))
            .expect("first paragraph")
            .commit()
            .expect("no-op commit");
        assert!(commit.patch().is_noop());
        assert!(commit.patch().is_noop());
        assert_eq!(commit.package().fingerprint(), source.fingerprint());
        assert!(Arc::ptr_eq(&commit.package().inner, &source.inner));
        let mut output = Vec::new();
        commit
            .package()
            .write_to(&mut output)
            .expect("no-op output");
        assert_eq!(output, original);
    }

    #[test]
    fn length_change_and_partial_sink_are_typed_failures() {
        let bytes = fixture("documentProperties.doc");
        let source = Package::from_bytes(bytes).expect("source-backed DOC fixture");
        let mut transaction = source
            .edit_paragraph(Position::new(0))
            .expect("first paragraph");
        let too_long = format!("{}x", transaction.text().expect("resolve paragraph"));
        assert_eq!(
            transaction.set_text(too_long).unwrap_err().to_string(),
            Refusal::LengthChange.to_string()
        );
        let commit = transaction
            .commit()
            .expect("unchanged transaction is a no-op");
        let mut sink = FailingSink { remaining: 9 };
        let error = commit.package().write_to(&mut sink).unwrap_err();
        assert!(matches!(
            error,
            Error::Overlay(OverlayError::IncompleteOutput { .. })
        ));
    }

    #[test]
    fn piece_relative_payload_readback_uses_a_later_paragraph() {
        let bytes = fixture("lists-margins.doc");
        let source = Package::from_bytes_with_policy(bytes, fixture_edit_policy())
            .expect("source-backed DOC fixture");
        let mut transaction = source
            .edit_paragraph(Position::new(1))
            .expect("second paragraph");
        let original = transaction.text().expect("resolve paragraph").to_owned();
        let Some((offset, character)) = original
            .char_indices()
            .find(|(_, value)| value.is_ascii_alphabetic())
        else {
            return;
        };
        let next = if character == 'a' { 'b' } else { 'a' };
        let mut replacement = original.clone();
        replacement.replace_range(offset..offset + character.len_utf8(), &next.to_string());
        transaction
            .set_text(replacement.clone())
            .expect("same width");
        let commit = transaction.commit().expect("second paragraph commit");
        assert_eq!(
            commit.package().paragraph(Position::new(1)).unwrap().text(),
            replacement
        );
    }

    #[test]
    fn fib_limit_below_fixed_prefix_is_rejected_before_open() {
        let bytes = fixture("documentProperties.doc");
        let limits = Limits::default().with_max_fib_bytes(FIB_BASE_PREFIX - 1);
        assert!(matches!(
            Package::open_with_options(Arc::new(OwnedSource::new(bytes)), OpenOptions::new(limits),),
            Err(Error::Limit(_))
        ));
    }

    #[test]
    fn zero_builder_limits_are_rejected_before_open() {
        let limits = Limits::default().with_max_prefix_units(0);
        assert!(matches!(
            Package::open_with_options(
                Arc::new(OwnedSource::new(Vec::new())),
                OpenOptions::new(limits),
            ),
            Err(Error::Limit(message)) if message.contains("non-zero")
        ));
    }

    #[test]
    fn fib_fc_min_must_follow_the_complete_fib() {
        let mut writer = crate::builder::Builder::new();
        let text = "x".repeat(SCAN_CHUNK_UNITS * 2);
        writer.add_paragraph(&text).expect("DOC fixture");
        let mut output = io::Cursor::new(Vec::new());
        writer
            .build()
            .unwrap()
            .write_to(&mut output)
            .expect("DOC fixture");
        let mut bytes = output.into_inner();
        let mut file = litchi_cfb::OleFile::open(
            io::Cursor::new(bytes.clone()),
            litchi_cfb::OleFileLimits::default(),
        )
        .expect("CFB fixture");
        let word = file
            .open_stream(&[WORD_DOCUMENT])
            .expect("WordDocument fixture");
        let count = usize::from(read_u16(&word, FIB_POINTER_COUNT, "FIB pointer count").unwrap());
        let fib_len = FIB_POINTERS
            .checked_add(count.checked_mul(8).expect("FIB size"))
            .expect("FIB size");
        let word_entry = file
            .list_directory_entries(&[])
            .expect("CFB directory")
            .into_iter()
            .find(|entry| entry.name == WORD_DOCUMENT)
            .expect("WordDocument entry");
        assert!(!word_entry.is_minifat);
        let sector_size = 1_usize << usize::from(u16::from_le_bytes([bytes[30], bytes[31]]));
        let physical = (u64::from(word_entry.start_sector) + 1)
            .checked_mul(u64::try_from(sector_size).expect("sector size"))
            .and_then(|offset| offset.checked_add(u64::try_from(FIB_FC_MIN).expect("offset")))
            .and_then(|offset| usize::try_from(offset).ok())
            .expect("WordDocument FIB offset");
        let malformed = u32::try_from(fib_len - 1).expect("FIB length");
        bytes[physical..physical + 4].copy_from_slice(&malformed.to_le_bytes());
        assert!(matches!(
            Package::from_bytes(bytes),
            Err(Error::InvalidData(message)) if message.contains("fcMin overlaps")
        ));
    }

    #[test]
    fn clx_fc_bounds_and_unicode_alignment_are_closed() {
        fn one_piece(raw_fc: u32, cp_end: u32) -> Vec<u8> {
            let mut data = vec![2, 16, 0, 0, 0];
            data.extend_from_slice(&0_u32.to_le_bytes());
            data.extend_from_slice(&cp_end.to_le_bytes());
            data.extend_from_slice(&0_u16.to_le_bytes());
            data.extend_from_slice(&raw_fc.to_le_bytes());
            data.extend_from_slice(&0_u16.to_le_bytes());
            data
        }

        let limits = Limits::default();
        assert!(matches!(
            parse_clx(&one_piece(198, 2), 1_024, 2, 200, 300, limits),
            Err(Error::Refused(Refusal::AmbiguousTopology))
        ));
        assert!(matches!(
            parse_clx(&one_piece(298, 2), 1_024, 2, 200, 300, limits),
            Err(Error::Refused(Refusal::AmbiguousTopology))
        ));
        assert!(matches!(
            parse_clx(&one_piece(201, 1), 1_024, 1, 200, 300, limits),
            Err(Error::Refused(Refusal::AmbiguousTopology))
        ));
    }

    /// A same-width replacement of paragraph 0 that changes its first ASCII
    /// letter.
    fn same_width_edit(source: &Package) -> String {
        let mut replacement = source
            .paragraph(Position::new(0))
            .expect("first paragraph")
            .text()
            .to_owned();
        let (offset, character) = replacement
            .char_indices()
            .find(|(_, value)| value.is_ascii_alphabetic())
            .expect("an ASCII letter");
        let next = if character == 'a' { 'b' } else { 'a' };
        replacement.replace_range(offset..offset + character.len_utf8(), &next.to_string());
        replacement
    }

    /// Commits `replacement` as paragraph 0 of `bytes` under `policy`.
    fn commit_first_paragraph(
        bytes: Vec<u8>,
        policy: ProtectionPolicy,
        replacement: &str,
    ) -> Result<Commit> {
        let mut transaction =
            Package::from_bytes_with_policy(bytes, policy)?.edit_paragraph(Position::new(0))?;
        transaction.set_text(replacement.to_owned())?;
        transaction.commit()
    }

    #[test]
    fn a_libreoffice_fib_and_dop_as_checked_in_are_editable() {
        // nFib 0x0101 with a zero cswNew and a 610-byte DOP.
        let bytes = fixture("documentProperties.doc");
        let source = Package::from_bytes(bytes.clone()).expect("LibreOffice DOC");
        assert_eq!(source.inner.protection, EditProtection::None);
        let replacement = same_width_edit(&source);
        let _commit = commit_first_paragraph(bytes, ProtectionPolicy::default(), &replacement)
            .expect("unprotected same-width edit");
    }

    #[test]
    fn locked_tracked_changes_are_document_protection_not_a_revision_refusal() {
        // fLockRev, with the fRevMarking it requires, restricts editing: it is
        // document protection, which an explicit capability can authorize,
        // rather than this owner's refusal of revision marking.
        let bytes = with_dop("documentProperties.doc", |dop| {
            dop[7] |= 0x40;
            dop[5] |= 0x80;
        });
        let source = Package::from_bytes(bytes.clone()).expect("locked DOC");
        assert_eq!(source.inner.protection, EditProtection::Document);
        let replacement = same_width_edit(&source);
        assert!(matches!(
            commit_first_paragraph(bytes.clone(), ProtectionPolicy::default(), &replacement),
            Err(Error::Refused(Refusal::Protected))
        ));
        let _commit = commit_first_paragraph(bytes, fixture_edit_policy(), &replacement)
            .expect("authorized protected edit");

        // Revision marking alone is refused at open.
        let marking = with_dop("documentProperties.doc", |dop| dop[5] |= 0x80);
        assert!(matches!(
            Package::from_bytes(marking),
            Err(Error::Refused(Refusal::Revision))
        ));
    }

    #[test]
    fn dop2003_enforced_restriction_is_protected_but_unrestricted_mode_is_not() {
        // The 610-byte DOP reaches the Dop2003 enforcement byte 598.
        for (flags, expected) in [
            (0x08 | 3 << 4, EditProtection::Document),
            (0x08 | 7 << 4, EditProtection::None),
            (3 << 4, EditProtection::None),
        ] {
            let bytes = with_dop("documentProperties.doc", |dop| {
                dop[598] = (dop[598] & 0x87) | flags;
            });
            assert_eq!(
                Package::from_bytes(bytes)
                    .expect("DOC fixture")
                    .inner
                    .protection,
                expected,
                "{flags:#04x}"
            );
        }
    }

    #[test]
    fn malformed_protection_is_readable_but_rejected_even_with_explicit_policy() {
        // fLockAtn together with fLockRev breaks an MS-DOC requirement (2.7.2),
        // and a DOP of 83 bytes cannot hold DopBase.
        let malformed_fields = with_dop("documentProperties.doc", |dop| {
            dop[6] |= 0x10;
            dop[7] |= 0x40;
            dop[5] |= 0x80;
        });
        let short_dop = with_streams(&fixture("documentProperties.doc"), |word, _| {
            let pointer = FIB_POINTERS + 31 * 8 + 4;
            word[pointer..pointer + 4].copy_from_slice(&83u32.to_le_bytes());
        });
        for bytes in [malformed_fields, short_dop] {
            let source = Package::from_bytes(bytes.clone()).expect("malformed DOC fixture");
            assert_eq!(source.inner.protection, EditProtection::Unrecognized);
            let replacement = same_width_edit(&source);
            for policy in [ProtectionPolicy::default(), fixture_edit_policy()] {
                assert!(matches!(
                    commit_first_paragraph(bytes.clone(), policy, &replacement),
                    Err(Error::Refused(Refusal::UnknownProtection))
                ));
            }
        }
    }

    /// The source's own protection verdict: its bounded FIB and table readers
    /// feeding the shared classifier, before its other admission refusals
    /// (fields, drawings and so on).
    fn source_protection(bytes: &[u8]) -> Result<EditProtection> {
        let limits = Limits::default();
        let source: Arc<dyn ReadAt> = Arc::new(OwnedSource::new(bytes.to_vec()));
        let shared =
            SharedOleFile::open(source, SharedOleFileLimits::new(limits.max_input_bytes)?)?;
        let (table_name, fib) = read_fib(&shared, limits)?;
        classify_source_protection(&shared, &table_name, &fib, limits)
            .map(|(protection, _)| protection)
    }

    /// The verdict of `Snapshot::protection`, which the tracked-revision
    /// editor shares.
    fn shared_protection(bytes: &[u8]) -> Option<EditProtection> {
        crate::package::property_set::Snapshot::from_bytes(bytes.to_vec())
            .ok()
            .map(|snapshot| snapshot.protection())
    }

    fn doc_files(directory: &std::path::Path, output: &mut Vec<std::path::PathBuf>) {
        for entry in std::fs::read_dir(directory).expect("test-data directory") {
            let path = entry.expect("test-data entry").path();
            if path.is_dir() {
                doc_files(&path, output);
            } else if path
                .extension()
                .is_some_and(|extension| extension.eq_ignore_ascii_case("doc"))
            {
                output.push(path);
            }
        }
    }

    /// The positional source classifies protection with the shared classifier,
    /// so the two entry points agree on every DOC in `test-data`. The source
    /// refuses encrypted and pre-Word 97 sources before it reads protection;
    /// the shared verdict for those is `Unknown`.
    #[test]
    fn source_protection_agrees_with_the_shared_classifier_on_every_doc_fixture() {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
        let mut files = Vec::new();
        doc_files(&root, &mut files);
        files.sort();
        // The native Office corpus adds 17 DOC files to the original 58, the
        // equation corpus adds one, the GovDocs1 Word 6.0/95 set four, the
        // GovDocs1 edit fixture one, the GovDocs1 Word for Windows 2.0 set
        // three, the GovDocs1 Word for MS-DOS set four, the GovDocs1 Word for
        // Macintosh 4/5 set three, the GovDocs1 fast-saved paragraph-mark
        // set two and the GovDocs1 special-character and table-layout set
        // two, the anchored-text and advisory edit fixtures five, the
        // picture and revision edit and open paragraph ends one each,
        // Writer underline one, Word defaults two, tables and objects one each, watermarks four.
        assert_eq!(files.len(), 111);
        let mut compared = 0;
        for path in &files {
            let bytes = std::fs::read(path).expect("DOC fixture");
            let name = path.strip_prefix(&root).expect("fixture path").display();
            match (shared_protection(&bytes), source_protection(&bytes)) {
                (shared, Ok(source)) => {
                    assert_eq!(shared, Some(source), "{name}");
                    compared += 1;
                },
                (
                    Some(EditProtection::Unknown),
                    Err(Error::Refused(Refusal::Encrypted | Refusal::UnsupportedSource)),
                )
                | (None, Err(_)) => {},
                (shared, Err(error)) => panic!("{name}: shared {shared:?}, source: {error}"),
            }
        }
        // Sixteen native documents, the equation corpus, the GovDocs1 edit
        // fixture, the GovDocs1 fast-saved Word 97 fixture, the generated
        // edit fixture, the fixture with open paragraph ends and the Writer
        // underline, Word defaults, table, object and watermark fixtures are plaintext.
        // Password-protected and older inputs are refused before this check.
        assert_eq!(compared, 85);
    }

    /// Crafted DOP mutations: every `DopBase` lock, the password hash, their
    /// MS-DOC combinations, `Dop2003` modes 0 to 7 with and without
    /// enforcement, and bits beside them that are not protection.
    fn crafted_dop_mutations() -> Vec<(String, fn(&mut [u8], u8) -> bool, u8)> {
        fn dop_base(dop: &mut [u8], which: u8) -> bool {
            match which {
                0 => {},
                1 => dop[6] |= 0x10,
                2 => dop[7] |= 0x02,
                3 => {
                    dop[7] |= 0x40;
                    dop[5] |= 0x80;
                },
                4 => {
                    dop[7] |= 0x40;
                    dop[5] &= !0x80;
                },
                5 => dop[78..82].copy_from_slice(&0x1234_5678u32.to_le_bytes()),
                6 => dop[78..82].copy_from_slice(&0x8000_0000u32.to_le_bytes()),
                7 => {
                    dop[7] |= 0x02;
                    dop[6] |= 0x10;
                },
                8 => {
                    dop[7] |= 0x42;
                    dop[5] |= 0x80;
                },
                9 => {
                    dop[6] |= 0x10;
                    dop[7] |= 0x40;
                    dop[5] |= 0x80;
                },
                10 => {
                    dop[5] |= 0x20;
                    dop[7] &= !0x02;
                },
                11 => {
                    dop[5] |= 0x20;
                    dop[7] |= 0x02;
                },
                12 => dop[7] |= 0x20,
                _ => unreachable!("DopBase mutation"),
            }
            true
        }
        fn dop2002(dop: &mut [u8], which: u8) -> bool {
            if dop.len() <= 594 {
                return false;
            }
            match which {
                0 => {
                    dop[594] |= 0x01;
                    dop[6] |= 0x10;
                },
                1 => dop[594] |= 0x22,
                2 => {
                    dop[594] |= 0x40;
                    dop[6] |= 0x10;
                },
                _ => unreachable!("Dop2002 mutation"),
            }
            true
        }
        fn enforced(dop: &mut [u8], mode: u8) -> bool {
            if dop.len() <= 598 {
                return false;
            }
            dop[598] = (dop[598] & 0x87) | 0x08 | mode << 4;
            true
        }
        fn unenforced(dop: &mut [u8], mode: u8) -> bool {
            if dop.len() <= 598 {
                return false;
            }
            dop[598] = (dop[598] & 0x87) | mode << 4;
            true
        }
        let base: fn(&mut [u8], u8) -> bool = dop_base;
        let dop2002_bits: fn(&mut [u8], u8) -> bool = dop2002;
        let mut mutations: Vec<(String, fn(&mut [u8], u8) -> bool, u8)> = (0..13)
            .map(|which| (format!("dop-base-{which}"), base, which))
            .collect();
        mutations.extend((0..3).map(|which| (format!("dop2002-{which}"), dop2002_bits, which)));
        for mode in 0..8 {
            mutations.push((format!("enforced-{mode}"), enforced, mode));
            mutations.push((format!("unenforced-{mode}"), unenforced, mode));
        }
        mutations
    }

    /// Crafted FIB variants, applied to `WordDocument`; `false` when a variant
    /// does not apply to this FIB.
    fn crafted_fib_variant(word: &mut [u8], variant: &str) -> bool {
        let count = usize::from(u16::from_le_bytes([word[152], word[153]]));
        let pointer_end = FIB_POINTERS + count * 8;
        let csw_new = u16::from_le_bytes([word[pointer_end], word[pointer_end + 1]]);
        match variant {
            "as-is" => {},
            "nfib-c0" => word[2..4].copy_from_slice(&0x00C0u16.to_le_bytes()),
            "nfib-c2" => word[2..4].copy_from_slice(&0x00C2u16.to_le_bytes()),
            "nfib-c3" => word[2..4].copy_from_slice(&0x00C3u16.to_le_bytes()),
            "cswnew-0" => word[pointer_end..pointer_end + 2].fill(0),
            "cswnew-0-nfibnew" => {
                if csw_new == 0 {
                    return false;
                }
                let n_fib_new = [word[pointer_end + 2], word[pointer_end + 3]];
                word[2..4].copy_from_slice(&n_fib_new);
                word[pointer_end..pointer_end + 2].fill(0);
            },
            "cswnew-wrong" => {
                let wrong: u16 = if csw_new == 2 { 5 } else { 2 };
                word[pointer_end..pointer_end + 2].copy_from_slice(&wrong.to_le_bytes());
            },
            // fEncrypted is bit 8 of the FIB flags.
            "encrypted" => word[FIB_FLAGS + 1] |= 0x01,
            _ => unreachable!("FIB variant"),
        }
        true
    }

    /// Every crafted document for one fixture: DOP mutations under each FIB
    /// variant, the DOP length sweep with and without enforcement at byte 598,
    /// and malformed range-protection pointers.
    fn crafted_documents(name: &str) -> Vec<(String, Vec<u8>)> {
        // Neither classifier reads a stream other than WordDocument and the
        // table stream, so the others are dropped once to keep each crafted
        // compound file small.
        let mut stripped = object_editor(&fixture(name));
        let others = litchi_cfb::OleFile::open(
            io::Cursor::new(fixture(name)),
            litchi_cfb::OleFileLimits::default(),
        )
        .expect("fixture CFB")
        .list_directory_entries(&[])
        .expect("fixture root")
        .into_iter()
        .filter(|entry| {
            entry.entry_type == STGTY_STREAM
                && ![WORD_DOCUMENT, TABLE_0, TABLE_1].contains(&entry.name.as_str())
        })
        .map(|entry| vec![entry.name.clone()])
        .collect::<Vec<_>>();
        stripped
            .remove_streams(others.iter().map(Vec::as_slice))
            .expect("stream removal");
        let stripped_bytes =
            crate::package::object_edit_bytes(&stripped).expect("stripped fixture");
        let opened = object_editor(&stripped_bytes);
        let word = opened
            .stream(&[WORD_DOCUMENT.to_string()])
            .expect("WordDocument")
            .to_vec();
        let mut documents = Vec::new();
        for variant in [
            "as-is",
            "nfib-c0",
            "nfib-c2",
            "nfib-c3",
            "cswnew-0",
            "cswnew-0-nfibnew",
            "cswnew-wrong",
            "encrypted",
        ] {
            let full = matches!(
                variant,
                "as-is" | "nfib-c0" | "nfib-c2" | "cswnew-0-nfibnew"
            );
            for (label, mutate, argument) in crafted_dop_mutations() {
                if !full && label != "dop-base-0" && label != "dop-base-1" {
                    continue;
                }
                let mut applies = true;
                let document = edit_streams(opened.clone(), |word, table| {
                    applies = crafted_fib_variant(word, variant)
                        && mutate(&mut table[dop_range(word)], argument);
                });
                if applies {
                    documents.push((format!("{name} {variant} {label}"), document));
                }
            }
        }
        for length in [
            83usize, 84, 499, 500, 543, 544, 593, 594, 595, 597, 598, 599, 600, 601, 609, 610, 615,
            616, 617, 673, 674, 675, 689, 690, 691, 693, 694, 695,
        ] {
            for enforce in [false, true] {
                let document = edit_streams(opened.clone(), |word, table| {
                    let range = dop_range(word);
                    let end = range.start + length.max(600);
                    if end > table.len() {
                        table.resize(end, 0);
                    }
                    let byte = &mut table[range.start + 598];
                    if enforce {
                        *byte = (*byte & 0x87) | 0x08 | 3 << 4;
                    } else if range.len() <= 598 {
                        *byte &= !0x08;
                    }
                    let pointer = FIB_POINTERS + 31 * 8 + 4;
                    word[pointer..pointer + 4]
                        .copy_from_slice(&u32::try_from(length).unwrap().to_le_bytes());
                });
                documents.push((
                    format!("{name} lcbDop {length} enforce {enforce}"),
                    document,
                ));
            }
        }
        let count = usize::from(u16::from_le_bytes([word[152], word[153]]));
        if count > 144 {
            for index in 141..=144usize {
                let document = edit_streams(opened.clone(), |word, _| {
                    let pointer = FIB_POINTERS + index * 8;
                    word[pointer..pointer + 4].fill(0);
                    word[pointer + 4..pointer + 8].copy_from_slice(&12u32.to_le_bytes());
                });
                documents.push((format!("{name} range pointer {index}"), document));
            }
        }
        documents
    }

    /// Asserts that the source and the shared classifier give the same
    /// verdict for every document [`crafted_documents`] builds from `name`,
    /// and returns how many documents there were and how many both classified.
    /// The source refuses an encrypted FIB before it reads protection, and a
    /// FIB whose shape the classifier cannot prove, or a crafted `cswNew`
    /// that runs into the text, may also break this reader's own structure
    /// checks.
    fn crafted_protection_agreement(name: &str) -> (usize, usize) {
        let mut cases = 0;
        let mut compared = 0;
        for (label, bytes) in crafted_documents(name) {
            cases += 1;
            match (shared_protection(&bytes), source_protection(&bytes)) {
                (shared, Ok(source)) => {
                    assert_eq!(shared, Some(source), "{label}");
                    compared += 1;
                },
                (_, Err(Error::Refused(Refusal::Encrypted))) if label.contains(" encrypted ") => {},
                (Some(EditProtection::Unknown), Err(Error::InvalidData(_))) => {},
                // A crafted cswNew that runs FibRgCswNew into the text breaks
                // this reader's fcMin check, while the shared classifier only
                // needs the FIB bytes to hold it and reads the DOP.
                (Some(_), Err(Error::InvalidData(_))) if label.contains(" cswnew-wrong ") => {},
                (shared, Err(error)) => panic!("{label}: shared {shared:?}, source: {error}"),
            }
        }
        (cases, compared)
    }

    /// 1,730 crafted protection records, one test per fixture.
    macro_rules! crafted_protection_agreement_tests {
        ($($test:ident: $name:literal => $cases:literal, $compared:literal;)*) => {$(
            #[test]
            fn $test() {
                assert_eq!(crafted_protection_agreement($name), ($cases, $compared));
            }
        )*};
    }

    crafted_protection_agreement_tests! {
        crafted_protection_agrees_on_a_word97_fib: "tdf71749_with_footnote.doc" => 103, 101;
        crafted_protection_agrees_on_a_second_word97_fib: "HeaderFooterProblematic.doc" => 103, 101;
        crafted_protection_agrees_on_a_word2003_fib: "FloatingPictures.doc" => 196, 194;
        crafted_protection_agrees_on_a_second_word2003_fib: "testPictures.doc" => 196, 194;
        crafted_protection_agrees_on_a_674_byte_dop: "NoHeadFoot.doc" => 196, 194;
        crafted_protection_agrees_on_a_690_byte_dop: "Lists.doc" => 196, 194;
        crafted_protection_agrees_on_a_694_byte_dop: "cjklist30.doc" => 196, 194;
        crafted_protection_agrees_on_a_libreoffice_fib: "picture.doc" => 160, 158;
        crafted_protection_agrees_on_a_libreoffice_fib_with_cswnew: "footnote.doc" => 192, 190;
        crafted_protection_agrees_on_a_bidi_word97_fib: "duplicate-style-names.doc" => 192, 188;
    }

    fn fixture_edit_policy() -> ProtectionPolicy {
        ProtectionPolicy::allow_protected(
            crate::parts::protection::ProtectionAuthorization::audited(
                "source-tests",
                "exercise protected source-backed mutation",
            )
            .expect("authorization fixture"),
        )
    }

    #[test]
    fn stable_token_mutation_is_rejected_before_paragraph_and_commit_access() {
        let bytes = fixture("documentProperties.doc");
        let hostile = Arc::new(StableMutationSource {
            bytes: Mutex::new(bytes),
            armed: AtomicBool::new(false),
            fired: AtomicBool::new(false),
        });
        let source: Arc<dyn ReadAt> = hostile.clone();
        let snapshot = Package::open(source).expect("source-backed DOC fixture");
        hostile.armed.store(true, Ordering::SeqCst);
        assert!(matches!(
            snapshot.paragraph(Position::new(0)),
            Err(Error::Overlay(
                OverlayError::SourceFingerprintChanged { .. }
            ))
        ));
        assert!(hostile.fired.load(Ordering::SeqCst));

        let bytes = fixture("documentProperties.doc");
        let hostile = Arc::new(StableMutationSource {
            bytes: Mutex::new(bytes),
            armed: AtomicBool::new(false),
            fired: AtomicBool::new(false),
        });
        let source: Arc<dyn ReadAt> = hostile.clone();
        let snapshot = Package::open(source).expect("source-backed DOC fixture");
        let transaction = snapshot
            .edit_paragraph(Position::new(0))
            .expect("first paragraph");
        hostile.armed.store(true, Ordering::SeqCst);
        assert!(matches!(
            transaction.commit(),
            Err(Error::Overlay(
                OverlayError::SourceFingerprintChanged { .. }
            ))
        ));
        assert!(hostile.fired.load(Ordering::SeqCst));
    }

    #[test]
    fn first_paragraph_scans_a_giant_piece_in_bounded_chunks() {
        let giant = "x".repeat(SCAN_CHUNK_UNITS * 8);
        let mut writer = crate::builder::Builder::new();
        let combined = format!("a\r{giant}");
        writer.add_paragraph(&combined).expect("giant paragraph");
        let mut output = io::Cursor::new(Vec::new());
        writer
            .build()
            .unwrap()
            .write_to(&mut output)
            .expect("DOC fixture");
        let counted = Arc::new(CountingSource::new(&output.into_inner()));
        let source: Arc<dyn ReadAt> = counted.clone();
        let snapshot = Package::open(source).expect("source-backed DOC fixture");
        let scan_chunk_cp = u32::try_from(SCAN_CHUNK_UNITS).expect("scan chunk size");
        assert!(
            snapshot
                .inner
                .layout
                .pieces
                .first()
                .is_some_and(|piece| piece.cp_end > scan_chunk_cp)
        );
        counted.total_bytes.store(0, Ordering::SeqCst);
        counted.max_read.store(0, Ordering::SeqCst);
        let paragraph = resolve_paragraph(
            &snapshot.inner.shared,
            &snapshot.inner.layout,
            Position::new(0),
            snapshot.inner.limits,
        )
        .expect("first paragraph");
        assert_eq!(paragraph.text, "a");
        assert!(counted.total_bytes.load(Ordering::SeqCst) < giant.len() as u64);
    }

    /// Hostile adapter that flips one tail byte after an exact read ordinal
    /// while keeping a stable version token.
    ///
    /// The ordinal lets a test place the mutation in every gap between the
    /// fence points of one open.
    struct ScheduledMutationSource {
        bytes: Mutex<Vec<u8>>,
        reads: AtomicUsize,
        request_sizes: Mutex<Vec<usize>>,
        mutate_after_read: AtomicUsize,
        /// Byte the hostile mutation flips, and the mask it flips it with.
        /// `None` means the last byte of the artifact, which is payload on the
        /// fixture these sweeps use; an explicit offset places the witness in
        /// the CFB allocation table instead.
        mutate_offset: Option<usize>,
        mutate_mask: u8,
        fired: AtomicBool,
    }

    impl ScheduledMutationSource {
        fn new(bytes: Vec<u8>, mutate_after_read: usize) -> Self {
            Self {
                bytes: Mutex::new(bytes),
                reads: AtomicUsize::new(0),
                request_sizes: Mutex::new(Vec::new()),
                mutate_after_read: AtomicUsize::new(mutate_after_read),
                mutate_offset: None,
                mutate_mask: 0x01,
                fired: AtomicBool::new(false),
            }
        }

        /// The same adapter with the witness byte placed at `offset`, flipped
        /// hard enough to break whatever structure covers it.
        fn with_offset(bytes: Vec<u8>, mutate_after_read: usize, offset: usize) -> Self {
            Self {
                mutate_offset: Some(offset),
                mutate_mask: 0xff,
                ..Self::new(bytes, mutate_after_read)
            }
        }

        fn current_bytes(&self) -> Vec<u8> {
            self.bytes.lock().expect("source lock").clone()
        }

        /// Ordinal of the first read that requests the complete artifact,
        /// which is the first chunk of the first complete identity pass.
        fn first_identity_read(&self, length: usize) -> usize {
            self.request_sizes
                .lock()
                .expect("size lock")
                .iter()
                .position(|size| *size == length)
                .expect("a complete-artifact fingerprint request")
                + 1
        }
    }

    impl ReadAt for ScheduledMutationSource {
        fn len(&self) -> io::Result<u64> {
            Ok(self.bytes.lock().expect("source lock").len() as u64)
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            let call = self.reads.fetch_add(1, Ordering::SeqCst) + 1;
            self.request_sizes
                .lock()
                .expect("size lock")
                .push(output.len());
            let mut bytes = self.bytes.lock().expect("source lock");
            let start = usize::try_from(offset)
                .map_err(|_error| io::Error::other("source offset does not fit usize"))?;
            let Some(input) = bytes.get(start..) else {
                return Ok(0);
            };
            let count = input.len().min(output.len());
            output[..count].copy_from_slice(&input[..count]);
            if call == self.mutate_after_read.load(Ordering::SeqCst)
                && !self.fired.swap(true, Ordering::SeqCst)
            {
                let target = self
                    .mutate_offset
                    .unwrap_or_else(|| bytes.len().saturating_sub(1));
                if let Some(byte) = bytes.get_mut(target) {
                    *byte ^= self.mutate_mask;
                }
            }
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            Ok(SourceVersion::new(0xD0C0_0589, 0))
        }
    }

    /// The `documentProperties.doc` fixture with its Word 2002 FIB made
    /// conforming (`cswNew` 2 with `nFibNew`), which strict FIB admission
    /// requires; the same-length `WordDocument` patch keeps the CFB layout.
    fn documentproperties_bytes() -> Vec<u8> {
        fixture("documentProperties.doc")
    }

    /// The source-identity fence still refuses a stable-token mutation placed
    /// in *every* gap between the fence points of one open.
    ///
    /// Before this change each identity pass hashed the artifact twice; the
    /// second hasher consumed the same bytes as the first because the splice
    /// list is empty, so its digest was value-identical and is now elided.
    /// That must not move a fence point: once the first complete identity pass
    /// has started, a mutation at any later read of the open must be refused
    /// by the open itself or by the mandatory readback that follows it.
    ///
    /// A mutation that lands *before* the first identity pass is not a fence
    /// failure — there is no earlier identity to disagree with — so the
    /// assertion for those ordinals is that the snapshot is bound to exactly
    /// the bytes that now exist.
    #[test]
    fn a_stable_token_mutation_after_every_open_read_is_still_refused() {
        let bytes = documentproperties_bytes();
        let clean = Arc::new(ScheduledMutationSource::new(bytes.clone(), usize::MAX));
        let clean_source: Arc<dyn ReadAt> = clean.clone();
        Package::open(clean_source).expect("clean source-backed DOC fixture");
        let reads = clean.reads.load(Ordering::SeqCst);
        let first_identity = clean.first_identity_read(bytes.len());
        assert!(
            reads > first_identity,
            "an open hashes after its first pass"
        );

        let mut refused = 0_usize;
        for ordinal in 1..=reads {
            let hostile = Arc::new(ScheduledMutationSource::new(bytes.clone(), ordinal));
            let source: Arc<dyn ReadAt> = hostile.clone();
            let outcome = Package::open(source).and_then(|snapshot| {
                snapshot.paragraph(Position::new(0))?;
                Ok(snapshot)
            });
            assert!(
                hostile.fired.load(Ordering::SeqCst),
                "read {ordinal} never fired"
            );
            match outcome {
                Err(Error::Overlay(OverlayError::SourceFingerprintChanged { .. })) => {
                    refused += 1;
                },
                Err(other) => panic!("read {ordinal} produced an unexpected error: {other:?}"),
                Ok(snapshot) => {
                    assert!(
                        ordinal < first_identity,
                        "read {ordinal} served an artifact that changed after its identity"
                    );
                    let settled = Package::from_bytes(hostile.current_bytes())
                        .expect("mutated artifact reopens");
                    assert_eq!(
                        snapshot.fingerprint(),
                        settled.fingerprint(),
                        "read {ordinal} retained an identity the artifact does not have"
                    );
                },
            }
        }
        assert_eq!(refused, reads - (first_identity - 1));
    }

    /// The same sweep across the mandatory readback, which brackets a paragraph
    /// read with complete identity passes.
    ///
    /// Only a mutation after the readback's very last read is invisible to it,
    /// which is true of any finite number of passes and is unchanged here.
    #[test]
    fn a_stable_token_mutation_after_every_readback_read_is_still_refused() {
        let bytes = documentproperties_bytes();
        let clean = Arc::new(ScheduledMutationSource::new(bytes.clone(), usize::MAX));
        let clean_source: Arc<dyn ReadAt> = clean.clone();
        let snapshot = Package::open(clean_source).expect("clean source-backed DOC fixture");
        let open_reads = clean.reads.load(Ordering::SeqCst);
        snapshot
            .paragraph(Position::new(0))
            .expect("clean first paragraph");
        let readback_reads = clean.reads.load(Ordering::SeqCst) - open_reads;
        assert!(
            readback_reads > 2,
            "a readback brackets the paragraph with complete identity passes"
        );

        for ordinal in 1..readback_reads {
            let hostile = Arc::new(ScheduledMutationSource::new(
                bytes.clone(),
                open_reads + ordinal,
            ));
            let source: Arc<dyn ReadAt> = hostile.clone();
            let snapshot = Package::open(source).expect("clean open");
            assert!(
                matches!(
                    snapshot.paragraph(Position::new(0)),
                    Err(Error::Overlay(
                        OverlayError::SourceFingerprintChanged { .. }
                    ))
                ),
                "readback read {ordinal} served a mutated artifact"
            );
            assert!(
                hostile.fired.load(Ordering::SeqCst),
                "readback read {ordinal} never fired"
            );
        }
    }

    /// The identity a snapshot retains is the complete source artifact digest
    /// whichever adapter supplies the bytes, and a no-op commit still publishes
    /// exactly those bytes.
    ///
    /// `litchi-cfb`'s `noop_plan_reports_the_source_digest_as_both_identities`
    /// pins that this digest is SHA-256 over the whole artifact; here it is
    /// pinned to be the same across the owned and the generic `ReadAt` path,
    /// which run a different number of identity passes.
    #[test]
    fn the_retained_identity_is_the_complete_source_artifact_digest() {
        let bytes = documentproperties_bytes();
        let owned = Package::from_bytes(bytes.clone()).expect("source-backed DOC");

        let generic: Arc<dyn ReadAt> =
            Arc::new(ScheduledMutationSource::new(bytes.clone(), usize::MAX));
        let generic = Package::open(generic).expect("generic source-backed DOC");
        assert_eq!(generic.fingerprint(), owned.fingerprint());

        let commit = owned
            .edit_paragraph(Position::new(0))
            .expect("first paragraph")
            .commit()
            .expect("no-op commit");
        assert!(commit.patch().is_noop());
        let mut output = Vec::new();
        commit
            .package()
            .write_to(&mut output)
            .expect("no-op output");
        assert_eq!(output, bytes);
    }

    struct CountingSource {
        bytes: Arc<[u8]>,
        total_bytes: AtomicU64,
        max_read: AtomicUsize,
        /// Reads that request the whole artifact from offset zero — one
        /// chunk of a complete identity scan on a fixture below 1 MiB.
        complete_reads: AtomicUsize,
    }

    impl CountingSource {
        fn new(bytes: &[u8]) -> Self {
            Self {
                bytes: Arc::from(bytes),
                total_bytes: AtomicU64::new(0),
                max_read: AtomicUsize::new(0),
                complete_reads: AtomicUsize::new(0),
            }
        }
    }

    impl ReadAt for CountingSource {
        fn len(&self) -> io::Result<u64> {
            u64::try_from(self.bytes.len())
                .map_err(|_error| io::Error::other("source length does not fit u64"))
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            let start = usize::try_from(offset)
                .map_err(|_error| io::Error::other("source offset does not fit usize"))?;
            let Some(input) = self.bytes.get(start..) else {
                return Ok(0);
            };
            let count = input.len().min(output.len());
            output[..count].copy_from_slice(&input[..count]);
            self.total_bytes.fetch_add(
                u64::try_from(count)
                    .map_err(|_error| io::Error::other("source read count does not fit u64"))?,
                Ordering::SeqCst,
            );
            self.max_read.fetch_max(count, Ordering::SeqCst);
            if start == 0 && count == self.bytes.len() {
                self.complete_reads.fetch_add(1, Ordering::SeqCst);
            }
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            Ok(SourceVersion::new(0xD0C0_0113, 0))
        }
    }

    /// The generic DOC open takes **three** complete artifact scans, not six,
    /// and `open` plus one paragraph read takes **nine**, not fourteen.
    ///
    /// The count is what the design claims, so it is asserted exactly: a lost
    /// fence point would shrink it silently otherwise.
    #[test]
    fn the_generic_open_takes_three_complete_scans_and_a_paragraph_read_nine() {
        let bytes = documentproperties_bytes();

        let counted = Arc::new(CountingSource::new(&bytes));
        let source: Arc<dyn ReadAt> = counted.clone();
        let snapshot = Package::open(source).expect("generic source-backed DOC fixture");
        assert_eq!(counted.complete_reads.load(Ordering::SeqCst), 3);
        snapshot
            .paragraph(Position::new(0))
            .expect("first paragraph");
        assert_eq!(counted.complete_reads.load(Ordering::SeqCst), 9);

        // Each `ensure_current` is three scans: one for the reduced call and
        // two for the call that keeps its pair.
        snapshot
            .paragraph(Position::new(0))
            .expect("first paragraph again");
        assert_eq!(counted.complete_reads.load(Ordering::SeqCst), 15);
    }

    /// A CFB allocation table mutated under the open, after the opening
    /// identity scan, is still reported as a source identity change and not as
    /// a corrupt file.
    ///
    /// The confirming scan of the opening identity call used to be the first
    /// observation to re-read those bytes. With it gone the retained index
    /// parse reaches them first and would report `CorruptedFile`, blaming the
    /// file for damage the caller's own writer did. The observation is
    /// relocated onto that parse's error branch; this is the test of the
    /// relocation.
    #[test]
    fn a_table_mutated_after_the_opening_scan_is_still_an_identity_change() {
        let bytes = documentproperties_bytes();
        let clean = Package::from_bytes(bytes.clone()).expect("clean DOC fixture");

        // Reads 7, 8 and 9 are the composed reopen inside the opening identity
        // call; a mutation of FAT byte 520 after any of them is invisible to
        // that reopen and reaches the retained index parse first.
        for ordinal in 7..=10 {
            let hostile = Arc::new(ScheduledMutationSource::with_offset(
                bytes.clone(),
                ordinal,
                520,
            ));
            let source: Arc<dyn ReadAt> = hostile.clone();
            match Package::open(source) {
                Err(Error::Overlay(OverlayError::SourceFingerprintChanged {
                    expected,
                    observed,
                })) => {
                    assert_eq!(expected, clean.fingerprint());
                    assert_ne!(observed, expected);
                },
                other => panic!("read {ordinal} reported {other:?}, not an identity change"),
            }
            assert!(hostile.fired.load(Ordering::SeqCst));
        }
    }

    /// The relocation is scoped, and these are the two boundaries it must not
    /// cross.
    #[test]
    fn the_relocation_leaves_the_composed_reopen_and_a_clean_artifact_alone() {
        let bytes = documentproperties_bytes();

        // A file that is malformed before anything is read keeps its own
        // structural error: the digest has not moved, so nothing is relocated.
        let mut damaged = bytes.clone();
        damaged[520] ^= 0xff;
        match Package::open(Arc::new(OwnedSource::new(damaged))) {
            Err(Error::Ole(OleError::CorruptedFile(_))) => {},
            other => panic!("a corrupt file must still be reported as one: {other:?}"),
        }

        // Reads 5 and 6 land inside the composed reopen of the opening
        // identity call, which re-reads the table itself. The digest has moved
        // at these ordinals too — the mutation follows the planning scan — so
        // what keeps `Overlay(Ole)` here is the relocation's scoping and
        // nothing else. An implementation is wrong if it reports an identity
        // change at either of them.
        for ordinal in 5..=6 {
            let hostile = Arc::new(ScheduledMutationSource::with_offset(
                bytes.clone(),
                ordinal,
                520,
            ));
            let source: Arc<dyn ReadAt> = hostile.clone();
            match Package::open(source) {
                Err(Error::Overlay(OverlayError::Ole(OleError::CorruptedFile(_)))) => {},
                other => panic!("read {ordinal} reported {other:?}, not the reopen's own error"),
            }
        }
    }

    /// The open's third identity call is gone, so a mutation that first becomes
    /// visible after the open's last comparison is accepted by `open` and
    /// refused by the first access.
    #[test]
    fn option_c_relocates_the_trailing_refusal_to_the_first_access() {
        let bytes = documentproperties_bytes();
        let clean = Arc::new(ScheduledMutationSource::new(bytes.clone(), usize::MAX));
        let clean_source: Arc<dyn ReadAt> = clean.clone();
        let reference = Package::open(clean_source).expect("clean open");
        let open_reads = clean.reads.load(Ordering::SeqCst);

        let hostile = Arc::new(ScheduledMutationSource::new(bytes, open_reads));
        let source: Arc<dyn ReadAt> = hostile.clone();
        let snapshot = Package::open(source).expect("the open's last read is a compared scan");
        assert!(hostile.fired.load(Ordering::SeqCst));

        // The retained accessors report what the open saw; that is what their
        // rustdoc now says, and it is the whole of the contract movement.
        assert_eq!(snapshot.fingerprint(), reference.fingerprint());
        assert_eq!(snapshot.len(), reference.len());

        // No byte is served past the fence.
        assert!(matches!(
            snapshot.paragraph(Position::new(0)),
            Err(Error::Overlay(
                OverlayError::SourceFingerprintChanged { .. }
            ))
        ));
        let mut edit = snapshot
            .edit_paragraph(Position::new(0))
            .expect("deferred edit construction");
        assert!(matches!(
            edit.text(),
            Err(Error::Overlay(
                OverlayError::SourceFingerprintChanged { .. }
            ))
        ));
    }

    struct StableMutationSource {
        bytes: Mutex<Vec<u8>>,
        armed: AtomicBool,
        fired: AtomicBool,
    }

    impl ReadAt for StableMutationSource {
        fn len(&self) -> io::Result<u64> {
            Ok(self.bytes.lock().expect("source lock").len() as u64)
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            let mut bytes = self.bytes.lock().expect("source lock");
            let start = usize::try_from(offset)
                .map_err(|_error| io::Error::other("source offset does not fit usize"))?;
            let Some(input) = bytes.get(start..) else {
                return Ok(0);
            };
            let count = input.len().min(output.len());
            output[..count].copy_from_slice(&input[..count]);
            if self.armed.load(Ordering::SeqCst) && !self.fired.swap(true, Ordering::SeqCst) {
                if let Some(last) = bytes.last_mut() {
                    *last ^= 0x01;
                }
            }
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            Ok(SourceVersion::new(0xD0C0_0112, 0))
        }
    }

    struct FailingSink {
        remaining: usize,
    }

    impl Write for FailingSink {
        fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
            if self.remaining == 0 {
                return Err(io::Error::other("test sink stopped"));
            }
            let accepted = self.remaining.min(bytes.len());
            self.remaining -= accepted;
            Ok(accepted)
        }

        fn flush(&mut self) -> io::Result<()> {
            Ok(())
        }
    }
}
