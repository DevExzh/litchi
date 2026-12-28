//! ODF package (ZIP archive) handling functionality.
//!
//! This module provides utilities for working with ODF files as ZIP archives,
//! including reading files, checking existence, and basic package operations.
//!
//! Uses soapberry-zip for high-performance zero-copy ZIP parsing.

mod prefix;

use crate::error::password_required;
use crate::leniency::ToleranceReport;
use crate::limits::SourceLimits;
pub use crate::package::ArchiveLimits;
use crate::package::{self, Archive, PreparedArchive};
#[cfg(any(unix, windows))]
use litchi_core::FileSource;
use litchi_core::{
    Error, ExecutionContext, ExecutionError, ReadAt, Resource, ResourceLimit, Result, SourceVersion,
};
use soapberry_zip::office::{
    ArchiveValidationPolicy as SourceArchiveValidationPolicy,
    IndexedArchive as SourceIndexedArchive,
};
use soapberry_zip::{ErrorKind as ZipErrorKind, ReaderAt as ZipReaderAt};
use std::cell::RefCell;
use std::io::{self, BufRead, Read};
#[cfg(any(unix, windows))]
use std::path::Path;
use std::sync::Arc;
use zeroize::Zeroizing;

pub(crate) fn zeroizing_password(password: impl Into<String>) -> Zeroizing<String> {
    Zeroizing::new(password.into())
}

/// Return whether a package member is a document or macro signature owner.
///
/// ODF producers may use any signature-owner filename below `META-INF/`; the
/// writer deliberately treats every member with the conventional
/// `signatures.xml` suffix as regenerated security metadata.  Keep this
/// predicate in the common package owner so readers and writers cannot drift
/// into different mutation policies.
#[must_use]
pub fn is_signature_owner_path(path: &str) -> bool {
    let under_meta_inf = path
        .split_once('/')
        .is_some_and(|(first, _)| first.eq_ignore_ascii_case("META-INF"));
    let suffix_start = path.len().saturating_sub("signatures.xml".len());
    under_meta_inf
        && path
            .as_bytes()
            .get(suffix_start..)
            .is_some_and(|suffix| suffix.eq_ignore_ascii_case(b"signatures.xml"))
}

/// An ODF package (ZIP file containing XML documents).
///
/// Uses soapberry-zip for efficient lazy decompression.
#[allow(
    clippy::module_name_repetitions,
    reason = "`Package` is the established public ODF archive reader name."
)]
pub struct Package<'data> {
    archive: Archive<'data>,
    manifest: Arc<super::manifest::Manifest>,
    mimetype: String,
    password: Option<&'data str>,
    /// The manifest root media-type fallback this view adopted,
    /// as the [`crate::leniency::PackageDefect::ManifestRootMediaTypeMissing`]
    /// context.
    manifest_root_fallback: Option<u16>,
}

/// Owned version of [`Package`] that owns the data buffer.
#[derive(Clone)]
#[allow(
    clippy::module_name_repetitions,
    reason = "`OwnedPackage` distinguishes the owning public archive handle."
)]
pub struct OwnedPackage {
    data: Arc<Vec<u8>>,
    index: PreparedArchive,
    password: Option<Zeroizing<String>>,
    limits: SourceLimits,
    strict_package: bool,
    tolerance: ToleranceReport,
    /// The `mimetype` member and the parsed manifest, read once: every
    /// [`Self::package`] view (and so every `has_file`, `mimetype` and
    /// `get_file`) used to read and strictly re-parse both. The bytes are
    /// immutable and the parse depends only on them and the retained
    /// limits, so clones share it.
    meta: Arc<std::sync::OnceLock<Arc<PackageMeta>>>,
}

/// The parsed package metadata a [`Package`] view starts from.
struct PackageMeta {
    mimetype: String,
    manifest: Arc<super::manifest::Manifest>,
    manifest_root_fallback: Option<u16>,
}

/// Metadata facts captured by the retained strict package index.
///
/// This type stays inside the ODF common crate.  It deliberately contains no
/// `soapberry-zip` records or wayfinders; callers use it only to reconstruct
/// the detector's conservative tri-state catalog decision without another
/// central-directory pass.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct PreparedCatalogFacts {
    pub(crate) canonical_names: bool,
    pub(crate) duplicate_free: bool,
    pub(crate) all_local_spans_bounded: bool,
    pub(crate) has_data_descriptor_entries: bool,
    pub(crate) has_zip64_metadata: bool,
    pub(crate) has_encrypted_entries: bool,
    pub(crate) archive_end_offset: u64,
    pub(crate) exact_catalog_marker: bool,
}

/// Failure from a callback-scoped, verified source member read.
#[derive(Debug)]
#[non_exhaustive]
pub enum SourceMemberReaderError<E> {
    /// A source, archive, freshness, or policy failure occurred.
    ///
    /// When the callback had already returned an error, it is retained in
    /// `callback_error` as secondary diagnostic information.
    Core {
        /// The primary typed common-core failure.
        error: Error,
        /// A callback failure observed before the primary failure.
        callback_error: Option<E>,
    },
    /// The callback failed after the member was fully drained and verified,
    /// or before abortable verification observed another failure.
    Callback(E),
}

impl<E> SourceMemberReaderError<E> {
    /// Return the primary common-core error, when present.
    #[must_use]
    pub fn core(&self) -> Option<&Error> {
        match self {
            Self::Core { error, .. } => Some(error),
            Self::Callback(_) => None,
        }
    }

    /// Return the callback failure, including one retained by a primary
    /// source or archive failure.
    #[must_use]
    pub fn callback(&self) -> Option<&E> {
        match self {
            Self::Core { callback_error, .. } => callback_error.as_ref(),
            Self::Callback(error) => Some(error),
        }
    }

    /// Extract the primary common-core error, if present.
    pub fn into_core(self) -> Option<Error> {
        match self {
            Self::Core { error, .. } => Some(error),
            Self::Callback(_) => None,
        }
    }

    /// Extract the callback failure, if one was returned.
    pub fn into_callback(self) -> Option<E> {
        match self {
            Self::Core { callback_error, .. } => callback_error,
            Self::Callback(error) => Some(error),
        }
    }
}

impl<E: std::fmt::Display> std::fmt::Display for SourceMemberReaderError<E> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Core {
                error,
                callback_error,
            } => match callback_error {
                Some(callback_error) => write!(
                    formatter,
                    "verified ODF source member reader failed: {error} (callback also failed: {callback_error})"
                ),
                None => write!(
                    formatter,
                    "verified ODF source member reader failed: {error}"
                ),
            },
            Self::Callback(error) => {
                write!(
                    formatter,
                    "verified ODF source member reader callback failed: {error}"
                )
            },
        }
    }
}

impl<E: std::error::Error + 'static> std::error::Error for SourceMemberReaderError<E> {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Core { error, .. } => Some(error),
            Self::Callback(error) => Some(error),
        }
    }
}

/// An immutable, lazily read ODF package backed by a positional source.
///
/// Opening scans and validates the ZIP central directory using the strict
/// package policy, then reads only `mimetype` and the manifest. Ordinary
/// member payloads remain in the source until [`Self::get_file`] or
/// [`Self::materialize`] is requested. Every source read checks the version
/// captured at open and reports [`Error::SourceChanged`] when it no longer
/// identifies the same source snapshot.
pub struct SourceBackedPackage {
    source: Arc<dyn ReadAt>,
    source_version: SourceVersion,
    source_length: u64,
    limits: SourceLimits,
    archive: SourceIndexedArchive<SourceReader>,
    manifest: super::manifest::Manifest,
    mimetype: String,
    password: Option<Zeroizing<String>>,
    tolerance: ToleranceReport,
}

impl std::fmt::Debug for SourceBackedPackage {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("SourceBackedPackage")
            .field("source_version", &self.source_version)
            .field("source_length", &self.source_length)
            .field("limits", &self.limits)
            .field("file_count", &self.archive.len())
            .finish_non_exhaustive()
    }
}

#[derive(Debug)]
pub(crate) struct SourceChangedIo {
    pub(crate) expected: SourceVersion,
    pub(crate) observed: SourceVersion,
}

impl std::fmt::Display for SourceChangedIo {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(
            formatter,
            "positional source changed (expected {:?}, observed {:?})",
            self.expected, self.observed
        )
    }
}

impl std::error::Error for SourceChangedIo {}

#[derive(Debug)]
pub(crate) struct SourceReadIo {
    pub(crate) source: io::Error,
}

#[derive(Debug)]
pub(crate) struct SourceExecutionIo {
    pub(crate) source: ExecutionError,
}

impl std::fmt::Display for SourceExecutionIo {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        self.source.fmt(formatter)
    }
}

impl std::error::Error for SourceExecutionIo {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        Some(&self.source)
    }
}

#[derive(Clone)]
struct PublicationInputAccounting {
    source: *const (),
    execution: Option<ExecutionContext>,
}

thread_local! {
    static PUBLICATION_INPUT_ACCOUNTING: RefCell<Vec<PublicationInputAccounting>> =
        const { RefCell::new(Vec::new()) };
}

pub(crate) struct PublicationInputGuard {
    source: *const (),
    active: bool,
}

impl Drop for PublicationInputGuard {
    fn drop(&mut self) {
        if !self.active {
            return;
        }
        PUBLICATION_INPUT_ACCOUNTING.with(|stack| {
            let mut stack = stack.borrow_mut();
            if stack
                .last()
                .is_some_and(|entry| entry.source == self.source)
            {
                stack.pop();
            } else if let Some(position) =
                stack.iter().rposition(|entry| entry.source == self.source)
            {
                stack.remove(position);
            }
        });
    }
}

fn source_identity(source: &Arc<dyn ReadAt>) -> *const () {
    Arc::as_ptr(source).cast::<()>()
}

fn active_publication_execution(source: &Arc<dyn ReadAt>) -> Option<ExecutionContext> {
    let identity = source_identity(source);
    PUBLICATION_INPUT_ACCOUNTING.with(|stack| {
        stack
            .borrow()
            .iter()
            .rev()
            .find(|entry| entry.source == identity)
            .and_then(|entry| entry.execution.clone())
    })
}

fn source_execution_io(source: ExecutionError) -> io::Error {
    io::Error::other(SourceExecutionIo { source })
}

fn read_source_at_accounted(
    source: &Arc<dyn ReadAt>,
    offset: u64,
    output: &mut [u8],
) -> io::Result<usize> {
    let Some(execution) = active_publication_execution(source) else {
        return source.read_at(offset, output);
    };
    execution.check().map_err(source_execution_io)?;
    if output.is_empty() {
        return source.read_at(offset, output);
    }

    let mut attempt = u64::try_from(output.len())
        .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "source read length overflow"))?;
    let (length, reservation) = loop {
        match execution.reserve(Resource::InputBytes, attempt) {
            Ok(reservation) => {
                let length = usize::try_from(attempt).map_err(|_| {
                    io::Error::new(io::ErrorKind::InvalidInput, "source read length overflow")
                })?;
                break (length, reservation);
            },
            Err(error) => {
                let ExecutionError::ResourceLimit(limit) = &error else {
                    return Err(source_execution_io(error));
                };
                let previous = limit.observed.saturating_sub(attempt);
                let available = limit.limit.saturating_sub(previous);
                let next = available.min(attempt.saturating_sub(1));
                if next == 0 {
                    return Err(source_execution_io(error));
                }
                attempt = next;
            },
        }
    };

    let read = source.read_at(offset, &mut output[..length])?;
    if read > length {
        let _ = reservation.commit(length as u64);
        return Err(io::Error::new(
            io::ErrorKind::InvalidData,
            "positional source reported more bytes than requested",
        ));
    }
    if !reservation.commit(read as u64) {
        return Err(io::Error::other(
            "source input reservation could not commit its accepted bytes",
        ));
    }
    execution.check().map_err(source_execution_io)?;
    Ok(read)
}

impl std::fmt::Display for SourceReadIo {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        self.source.fmt(formatter)
    }
}

impl std::error::Error for SourceReadIo {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        Some(&self.source)
    }
}

/// Adapter from Litchi's positional source contract to soapberry ZIP's
/// positional reader contract.
#[derive(Clone)]
pub(crate) struct SourceReader {
    source: Arc<dyn ReadAt>,
    expected: SourceVersion,
    length: u64,
}

impl SourceReader {
    fn check_version(&self) -> io::Result<()> {
        let observed = self.source.version().map_err(|source| {
            let kind = source.kind();
            io::Error::new(kind, SourceReadIo { source })
        })?;
        if observed != self.expected {
            return Err(io::Error::other(SourceChangedIo {
                expected: self.expected,
                observed,
            }));
        }
        Ok(())
    }
}

impl ZipReaderAt for SourceReader {
    fn read_at(&self, output: &mut [u8], offset: u64) -> io::Result<usize> {
        self.check_version()?;
        let Some(available) = self.length.checked_sub(offset) else {
            self.check_version()?;
            return Ok(0);
        };
        let available = usize::try_from(available).unwrap_or(usize::MAX);
        let requested = output.len().min(available);
        let read = match read_source_at_accounted(&self.source, offset, &mut output[..requested]) {
            Ok(read) => read,
            Err(source) => {
                self.check_version()?;
                let kind = source.kind();
                return Err(io::Error::new(kind, SourceReadIo { source }));
            },
        };
        if read > requested {
            return Err(io::Error::new(
                io::ErrorKind::InvalidData,
                SourceReadIo {
                    source: io::Error::new(
                        io::ErrorKind::InvalidData,
                        "positional source reported more bytes than requested",
                    ),
                },
            ));
        }
        self.check_version()?;
        Ok(read)
    }

    fn read_exact_at(&self, output: &mut [u8], offset: u64) -> io::Result<()> {
        let mut filled = 0_usize;
        while filled < output.len() {
            let current = offset.checked_add(filled as u64).ok_or_else(|| {
                io::Error::new(
                    io::ErrorKind::InvalidInput,
                    SourceReadIo {
                        source: io::Error::new(
                            io::ErrorKind::InvalidInput,
                            "positional source exact-read offset overflow",
                        ),
                    },
                )
            })?;
            let read = self.read_at(&mut output[filled..], current)?;
            if read == 0 {
                return Err(io::Error::new(
                    io::ErrorKind::UnexpectedEof,
                    SourceReadIo {
                        source: io::Error::new(
                            io::ErrorKind::UnexpectedEof,
                            "positional source ended before the requested range",
                        ),
                    },
                ));
            }
            filled = filled.checked_add(read).ok_or_else(|| {
                io::Error::new(
                    io::ErrorKind::InvalidData,
                    SourceReadIo {
                        source: io::Error::new(
                            io::ErrorKind::InvalidData,
                            "positional source exact-read progress overflow",
                        ),
                    },
                )
            })?;
        }
        Ok(())
    }
}

impl SourceBackedPackage {
    /// Open a positional ODF package with the default finite limits.
    pub fn from_read_at(source: Arc<dyn ReadAt>) -> Result<Self> {
        Self::from_read_at_with_options(source, crate::OpenOptions::new())
    }

    /// Open a positional ODF package under the source limits of one
    /// [`crate::OpenOptions`] envelope.
    pub fn from_read_at_with_options(
        source: Arc<dyn ReadAt>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        Self::from_read_at_with_limits_and_password_inner(
            source,
            options.source_limits_value(),
            None,
        )
    }

    /// Open a positional ODF package and retain a password for lazy entry
    /// decryption.
    pub fn from_read_at_with_password(
        source: Arc<dyn ReadAt>,
        password: impl Into<String>,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_read_at_with_limits_and_password_inner(
            source,
            SourceLimits::default(),
            Some(password),
        )
    }

    /// Open a positional ODF package under one [`crate::OpenOptions`]
    /// envelope and retain a password for lazy entry decryption.
    pub fn from_read_at_with_password_and_options(
        source: Arc<dyn ReadAt>,
        password: impl Into<String>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_read_at_with_limits_and_password_inner(
            source,
            options.source_limits_value(),
            Some(password),
        )
    }

    fn from_read_at_with_limits_and_password_inner(
        source: Arc<dyn ReadAt>,
        limits: SourceLimits,
        password: Option<Zeroizing<String>>,
    ) -> Result<Self> {
        let source_version = source.version()?;
        let source_length = source.len()?;
        let observed = source.version()?;
        if observed != source_version {
            return Err(Error::SourceChanged {
                expected: source_version,
                observed,
            });
        }
        if source_length > limits.max_input_bytes() {
            return Err(Error::ResourceLimit(ResourceLimit {
                resource: Resource::InputBytes,
                observed: source_length,
                limit: limits.max_input_bytes(),
                scope: Arc::from("ODF positional package"),
            }));
        }

        let reader = SourceReader {
            source: Arc::clone(&source),
            expected: source_version,
            length: source_length,
        };
        let archive_result = SourceIndexedArchive::from_reader_with_policy(
            reader,
            source_length,
            limits.archive().into_zip_limits(),
            SourceArchiveValidationPolicy::StrictPackage,
        );
        let mut tolerance = ToleranceReport::default();
        let archive = match archive_result {
            Ok(archive) => {
                // Strict indexing proves the `mimetype` member sits at offset
                // zero with matching local and central records. Any remaining
                // container deviation (compression, local extra field) is one
                // LibreOffice also reads past, so it is accepted and recorded
                // rather than rejected.
                ensure_source_version(source.as_ref(), source_version)?;
                if let Some(facts) = mimetype_member_facts(&archive, |offset, header| {
                    read_source_span_at(&source, source_version, source_length, offset, header)
                }) {
                    record_mimetype_deviations(&mut tolerance, facts);
                }
                archive
            },
            Err(error) => {
                let mapped = map_zip_error(error);
                match ensure_source_version(source.as_ref(), source_version) {
                    Err(changed @ Error::SourceChanged { .. }) => return Err(changed),
                    Err(other) => return Err(other),
                    Ok(()) => {},
                }
                // A re-zipped package whose `mimetype` member is not the first
                // entry fails strict indexing. Retry at the validation level
                // the ordinary owned owner (`OwnedPackage::from_bytes`)
                // already applies, and accept only when the member provably
                // deviates in a tolerated way; every other strict failure
                // keeps the original error.
                match tolerant_source_archive(
                    &source,
                    source_version,
                    source_length,
                    limits,
                    &mut tolerance,
                )? {
                    Some(archive) => archive,
                    None => return Err(mapped),
                }
            },
        };

        let mimetype = read_indexed_string_with_limit(
            &archive,
            "mimetype",
            limits.max_mimetype_bytes(),
            "ODF mimetype bytes",
            source.as_ref(),
            source_version,
        )?;
        let mimetype = fallible_string(mimetype.trim(), "ODF positional package mimetype")?;
        ensure_source_version(source.as_ref(), source_version)?;

        let manifest_xml = if prefer_current(
            source.as_ref(),
            source_version,
            Ok(archive.contains("META-INF/manifest.xml")),
        )? {
            read_indexed_string_with_limit(
                &archive,
                "META-INF/manifest.xml",
                limits.max_manifest_bytes(),
                "ODF manifest bytes",
                source.as_ref(),
                source_version,
            )?
        } else if prefer_current(
            source.as_ref(),
            source_version,
            Ok(archive.contains("manifest.xml")),
        )? {
            read_indexed_string_with_limit(
                &archive,
                "manifest.xml",
                limits.max_manifest_bytes(),
                "ODF manifest bytes",
                source.as_ref(),
                source_version,
            )?
        } else {
            return Err(Error::InvalidFormat(
                "No manifest.xml found in ODF package".to_string(),
            ));
        };
        let mut manifest = prefer_current(
            source.as_ref(),
            source_version,
            super::manifest::Manifest::for_package(&manifest_xml, password.is_some()),
        )?;
        adopt_manifest_root_fallback(&mut manifest, &mimetype, &mut tolerance);
        let mime_result = if manifest.mimetype == mimetype {
            Ok(())
        } else {
            Err(Error::InvalidFormat(format!(
                "ODF manifest root MIME type '{}' does not match mimetype '{}'",
                manifest.mimetype, mimetype
            )))
        };
        prefer_current(source.as_ref(), source_version, mime_result)?;

        Ok(Self {
            source,
            source_version,
            source_length,
            limits,
            archive,
            manifest,
            mimetype,
            password,
            tolerance,
        })
    }

    /// Open a filesystem-backed ODF package without slurping the source.
    #[cfg(any(unix, windows))]
    pub fn from_path(path: impl AsRef<Path>) -> Result<Self> {
        Self::from_read_at(Arc::new(FileSource::open(path)?))
    }

    /// Open a filesystem-backed ODF package under one [`crate::OpenOptions`]
    /// envelope.
    #[cfg(any(unix, windows))]
    pub fn from_path_with_options(
        path: impl AsRef<Path>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        Self::from_read_at_with_options(Arc::new(FileSource::open(path)?), options)
    }

    /// Open a filesystem-backed ODF package with a retained decryption
    /// password.
    #[cfg(any(unix, windows))]
    pub fn from_path_with_password(
        path: impl AsRef<Path>,
        password: impl Into<String>,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_read_at_with_limits_and_password_inner(
            Arc::new(FileSource::open(path)?),
            SourceLimits::default(),
            Some(password),
        )
    }

    /// Open a filesystem-backed ODF package under one [`crate::OpenOptions`]
    /// envelope with a retained decryption password.
    #[cfg(any(unix, windows))]
    pub fn from_path_with_password_and_options(
        path: impl AsRef<Path>,
        password: impl Into<String>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_read_at_with_limits_and_password_inner(
            Arc::new(FileSource::open(path)?),
            options.source_limits_value(),
            Some(password),
        )
    }

    /// Return the captured source version after checking that it remains
    /// current.
    pub fn source_version(&self) -> Result<SourceVersion> {
        self.ensure_current()?;
        Ok(self.source_version)
    }

    /// Clone the immutable positional source retained by this package.
    ///
    /// This is an internal facade handoff used by format owners that adopt an
    /// already validated package index. It does not materialize any member.
    #[doc(hidden)]
    #[must_use = "the cloned source keeps the prepared package snapshot alive"]
    pub fn source_arc(&self) -> Arc<dyn ReadAt> {
        Arc::clone(&self.source)
    }

    /// Return the physical source length captured at open.
    #[must_use]
    pub const fn len(&self) -> u64 {
        self.source_length
    }

    /// Return whether the captured source is empty.
    #[must_use]
    pub const fn is_empty(&self) -> bool {
        self.source_length == 0
    }

    /// Return the source package limits.
    #[must_use]
    pub const fn limits(&self) -> SourceLimits {
        self.limits
    }

    /// Everything a tolerant read repaired while this package was opened.
    ///
    /// An empty report means the package conformed; see
    /// [`crate::leniency::ToleranceReport`].
    #[inline]
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance
    }

    /// Return the package MIME type after checking source identity.
    pub fn mimetype(&self) -> Result<&str> {
        self.ensure_current()?;
        Ok(self.mimetype.as_str())
    }

    /// Return the parsed ODF manifest after checking source identity.
    pub fn manifest(&self) -> Result<&super::manifest::Manifest> {
        self.ensure_current()?;
        Ok(&self.manifest)
    }

    /// Check whether an archive member exists.
    pub fn has_file(&self, path: &str) -> Result<bool> {
        let result = (|| {
            self.ensure_current()?;
            let path = normalize_member_path(path)?;
            Ok(self.archive.contains(path))
        })();
        prefer_current(self.source.as_ref(), self.source_version, result)
    }

    /// Return the ZIP central-directory declared uncompressed size of one
    /// archive member without reading or decompressing its payload.
    ///
    /// This is metadata for the ZIP container member. For an ODF-encrypted
    /// entry it describes the stored ciphertext bytes, not the plaintext
    /// returned by [`Self::get_file`], and it is not independently verified
    /// until the payload is read.
    pub fn member_uncompressed_size(&self, path: &str) -> Result<Option<u64>> {
        let result = (|| {
            self.ensure_current()?;
            let path = normalize_member_path(path)?;
            if !self.archive.contains(path) {
                return Ok(None);
            }
            self.archive
                .metadata(path)
                .map(|metadata| Some(metadata.uncompressed_size()))
                .map_err(map_zip_error)
        })();
        prefer_current(self.source.as_ref(), self.source_version, result)
    }

    /// Return the declared size of one member after ODF materialization
    /// without reading or decompressing its payload.
    ///
    /// For an encrypted entry this returns the manifest's declared plaintext
    /// size, which is the size checked by the decryption path. For an
    /// unencrypted entry it returns the ZIP central-directory declaration.
    /// Both values are attacker-controlled metadata and are not proof of the
    /// decoded length. A missing member returns `Ok(None)`; an encrypted
    /// member without a manifest plaintext size returns an invalid-format
    /// error, matching [`Self::get_file`].
    pub fn member_materialized_size(&self, path: &str) -> Result<Option<u64>> {
        let result = (|| {
            self.ensure_current()?;
            let path = normalize_member_path(path)?;
            if !self.archive.contains(path) {
                return Ok(None);
            }
            let zip_size = self
                .archive
                .metadata(path)
                .map(|metadata| metadata.uncompressed_size())
                .map_err(map_zip_error)?;
            let Some(entry) = manifest_entry_for_path(&self.manifest, path)? else {
                return Ok(Some(zip_size));
            };
            if entry.encryption.is_some() {
                let size = entry.size.ok_or_else(|| {
                    Error::InvalidFormat(format!(
                        "Encrypted ODF entry '{path}' has no plaintext size"
                    ))
                })?;
                return Ok(Some(size));
            }
            Ok(Some(zip_size))
        })();
        prefer_current(self.source.as_ref(), self.source_version, result)
    }

    /// Check whether an archive member uses ZIP Store compression.
    pub fn is_stored(&self, path: &str) -> Result<bool> {
        let result = (|| {
            self.ensure_current()?;
            let path = normalize_member_path(path)?;
            self.archive.is_stored(path).map_err(map_zip_error)
        })();
        prefer_current(self.source.as_ref(), self.source_version, result)
    }

    /// Run a callback against one verified, unencrypted member without
    /// retaining its decoded payload.
    ///
    /// The callback receives a fixed-buffer [`BufRead`] view. It may consume a
    /// valid prefix early; the reader drains and verifies the complete member
    /// before returning. A callback error is returned only after successful
    /// archive finalization, and a callback panic unwinds without a drain.
    pub fn with_verified_member_reader<T, E, F>(
        &self,
        path: &str,
        callback: F,
    ) -> std::result::Result<T, SourceMemberReaderError<E>>
    where
        F: for<'reader> FnOnce(&'reader mut dyn BufRead) -> std::result::Result<T, E>,
    {
        self.with_verified_member_reader_inner(path, callback, false)
    }

    /// Run a callback against one verified, unencrypted member without
    /// retaining its decoded payload, aborting when the callback returns an
    /// error.
    ///
    /// A successful callback is still drained and fully verified. If the
    /// callback returns an error, the remaining member is not read or
    /// checksum-verified unless a source or archive failure was already
    /// observed by the callback. This advanced form is intended for callers
    /// whose cancellation or sink failure must stop source traversal. A
    /// callback panic unwinds without a drain.
    pub fn with_verified_member_reader_abortable<T, E, F>(
        &self,
        path: &str,
        callback: F,
    ) -> std::result::Result<T, SourceMemberReaderError<E>>
    where
        F: for<'reader> FnOnce(&'reader mut dyn BufRead) -> std::result::Result<T, E>,
    {
        self.with_verified_member_reader_inner(path, callback, true)
    }

    fn with_verified_member_reader_inner<T, E, F>(
        &self,
        path: &str,
        callback: F,
        abortable: bool,
    ) -> std::result::Result<T, SourceMemberReaderError<E>>
    where
        F: for<'reader> FnOnce(&'reader mut dyn BufRead) -> std::result::Result<T, E>,
    {
        // The bounded image reader and whole-member readers need the same
        // verification. Keep the caller's owned result outside the ZIP code.
        let mut call = Some(callback);
        let mut result = None;
        let status = self.stream_member(
            path,
            &mut |reader| {
                let value = call.take().ok_or(())?(reader);
                let ok = value.is_ok();
                result = Some(value);
                ok.then_some(()).ok_or(())
            },
            abortable,
        );
        if let Err(SourceMemberReaderError::Core {
            error,
            callback_error,
        }) = status
        {
            return Err(SourceMemberReaderError::Core {
                error,
                callback_error: callback_error.and_then(|_| result?.err()),
            });
        }
        result
            .ok_or_else(|| {
                source_member_core_error(Error::InvalidFormat(
                    "ODF member reader did not run".into(),
                ))
            })?
            .map_err(SourceMemberReaderError::Callback)
    }

    #[inline(never)]
    fn stream_member(
        &self,
        path: &str,
        callback: &mut dyn FnMut(&mut dyn BufRead) -> std::result::Result<(), ()>,
        abortable: bool,
    ) -> std::result::Result<(), SourceMemberReaderError<()>> {
        let result = (|| {
            self.ensure_current().map_err(source_member_core_error)?;
            let path = normalize_member_path(path).map_err(source_member_core_error)?;
            let entry_id = self.archive.entry_id(path).ok_or_else(|| {
                source_member_core_error(Error::InvalidFormat(format!(
                    "ODF package member '{path}' was not found"
                )))
            })?;
            self.archive
                .metadata_for(entry_id)
                .map_err(map_source_member_zip_error)
                .map_err(source_member_core_error)?;
            let manifest_entry =
                manifest_entry_for_path(&self.manifest, path).map_err(source_member_core_error)?;
            if manifest_entry.is_some_and(|entry| entry.encryption.is_some()) {
                super::encryption::require_support(crate::error::ENCRYPTED_OPEN)
                    .map_err(source_member_core_error)?;
                return Err(source_member_core_error(Error::InvalidFormat(format!(
                    "Encrypted ODF entry '{path}' cannot be streamed without decryption"
                ))));
            }
            self.ensure_current().map_err(source_member_core_error)?;

            let result = if abortable {
                self.archive
                    .with_verified_entry_reader_abortable(entry_id, callback)
            } else {
                self.archive.with_verified_entry_reader(entry_id, callback)
            };
            result.map_err(map_source_member_reader_error)
        })();

        match self.ensure_current() {
            Err(error) => Err(with_verified_member_primary_error(result, error)),
            Ok(()) => result,
        }
    }

    /// List package members without reading payload bytes.
    pub fn files(&self) -> Result<Vec<String>> {
        self.ensure_current()?;
        let mut files = Vec::new();
        files
            .try_reserve_exact(self.archive.len())
            .map_err(|error| Error::Allocation {
                resource: "ODF positional package file list",
                source: error,
            })?;
        for name in self.archive.file_names() {
            files.push(fallible_string(name, "ODF positional package file name")?);
        }
        self.ensure_current()?;
        Ok(files)
    }

    /// List embedded media members without reading their payloads.
    pub fn media_files(&self) -> Result<Vec<String>> {
        let files = self.files()?;
        let mut media = Vec::new();
        media
            .try_reserve(files.len())
            .map_err(|error| Error::Allocation {
                resource: "ODF positional package media list",
                source: error,
            })?;
        media.extend(
            files
                .into_iter()
                .filter(|path| package::is_media_path(path)),
        );
        self.ensure_current()?;
        Ok(media)
    }

    /// Read and verify one archive member, decrypting it when its manifest
    /// entry requires a retained password.
    pub fn get_file(&self, path: &str) -> Result<Vec<u8>> {
        let result = (|| {
            self.ensure_current()?;
            let path = normalize_member_path(path)?;
            let Some(entry) = manifest_entry_for_path(&self.manifest, path)? else {
                return self.read_entry(path);
            };
            let Some(encryption) = &entry.encryption else {
                return self.read_entry(path);
            };
            super::encryption::require_support(crate::error::ENCRYPTED_OPEN)?;
            if !self.is_stored(path)? {
                return Err(Error::InvalidFormat(format!(
                    "Encrypted ODF entry '{path}' must use ZIP Store"
                )));
            }
            let password = self
                .password
                .as_ref()
                .ok_or_else(|| Error::Refused(password_required(path)))?;
            let size = entry.size.ok_or_else(|| {
                Error::InvalidFormat(format!(
                    "Encrypted ODF entry '{path}' has no plaintext size"
                ))
            })?;
            super::encryption::validate_plaintext_size(size)?;
            let bytes = self.read_entry(path)?;
            super::encryption::decrypt_entry(&bytes, password, encryption, size)
        })();
        prefer_current(self.source.as_ref(), self.source_version, result)
    }

    /// Materialize an exact, source-checked owned package.
    ///
    /// This is the explicit transition from positional lazy access to the
    /// existing mutable/serialization owner. It reads exactly the captured
    /// source length, preserves the retained password credential and the
    /// opening [`ToleranceReport`], and revalidates source identity before
    /// returning.
    pub fn materialize(&self) -> Result<OwnedPackage> {
        self.ensure_current()?;
        let length = usize::try_from(self.source_length).map_err(|_| {
            Error::InvalidFormat("ODF positional source exceeds platform limits".to_string())
        })?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(length)
            .map_err(|error| Error::Allocation {
                resource: "ODF positional source materialization",
                source: error,
            })?;
        bytes.resize(length, 0);
        if let Err(error) = self.source.read_exact_at(0, &mut bytes) {
            match self.ensure_current() {
                Err(changed @ Error::SourceChanged { .. }) => return Err(changed),
                Err(other) => return Err(other),
                Ok(()) => return Err(error.into()),
            }
        }
        self.ensure_current()?;
        let bytes = Arc::new(bytes);
        let strict = OwnedPackage::from_shared_bytes_with_strict_policy_and_limits(
            Arc::clone(&bytes),
            self.limits,
        );
        // An open that tolerated a relocated `mimetype` member was indexed at
        // the ordinary `Normalized` level; materialize at the same level so
        // the owned package accepts exactly what this owner accepted.
        let built = match strict {
            Err(_error) if !self.tolerance.is_clean() => {
                OwnedPackage::from_shared_bytes_with_options(
                    bytes,
                    crate::OpenOptions::new().source_limits(self.limits),
                )
            },
            other => other,
        };
        let mut package = prefer_current(self.source.as_ref(), self.source_version, built)?;
        package.password = self.password.clone();
        // The owned rebuild re-derives the same container facts; carry the
        // opening report verbatim so nothing is recorded twice.
        package.tolerance = self.tolerance.clone();
        self.ensure_current()?;
        Ok(package)
    }

    /// Read inert document and macro signature metadata.
    pub fn digital_signatures(&self) -> Result<crate::signature::DigitalSignatures> {
        use crate::signature::{
            DOCUMENT_SIGNATURE_PATH, MACRO_SIGNATURE_PATH, parse_signature_container,
        };

        let mut result = crate::signature::DigitalSignatures::default();
        if self.has_file(DOCUMENT_SIGNATURE_PATH)? {
            result.document_signatures =
                parse_signature_container(&self.get_file(DOCUMENT_SIGNATURE_PATH)?)?;
        }
        if self.has_file(MACRO_SIGNATURE_PATH)? {
            result.macro_signatures =
                parse_signature_container(&self.get_file(MACRO_SIGNATURE_PATH)?)?;
        }
        self.ensure_current()?;
        Ok(result)
    }

    fn ensure_current(&self) -> Result<()> {
        ensure_source_version(self.source.as_ref(), self.source_version)
    }

    pub(crate) fn ensure_current_for_publication(&self) -> Result<()> {
        self.ensure_current()
    }

    pub(crate) const fn source_version_snapshot(&self) -> SourceVersion {
        self.source_version
    }

    pub(crate) fn source_version_observed(&self) -> io::Result<SourceVersion> {
        self.source.version()
    }

    pub(crate) fn source_length_observed(&self) -> io::Result<u64> {
        self.source.len()
    }

    pub(crate) fn begin_publication_input_accounting(
        &self,
        execution: Option<&ExecutionContext>,
    ) -> std::result::Result<PublicationInputGuard, std::collections::TryReserveError> {
        let source = source_identity(&self.source);
        let active = if let Some(execution) = execution {
            PUBLICATION_INPUT_ACCOUNTING.with(|stack| {
                let mut stack = stack.borrow_mut();
                stack.try_reserve(2)?;
                stack.push(PublicationInputAccounting {
                    source,
                    execution: Some(execution.clone()),
                });
                Ok::<(), std::collections::TryReserveError>(())
            })?;
            true
        } else {
            false
        };
        Ok(PublicationInputGuard { source, active })
    }

    pub(crate) fn suspend_publication_input_accounting(&self) -> PublicationInputGuard {
        let source = source_identity(&self.source);
        let active = PUBLICATION_INPUT_ACCOUNTING.with(|stack| {
            let mut stack = stack.borrow_mut();
            let accounting_active = stack
                .iter()
                .rev()
                .find(|entry| entry.source == source)
                .is_some_and(|entry| entry.execution.is_some());
            if !accounting_active {
                return false;
            }
            stack.push(PublicationInputAccounting {
                source,
                execution: None,
            });
            true
        });
        PublicationInputGuard { source, active }
    }

    pub(crate) fn source_read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        read_source_at_accounted(&self.source, offset, output)
    }

    pub(crate) fn source_read_exact_at(&self, offset: u64, output: &mut [u8]) -> io::Result<()> {
        let reader = SourceReader {
            source: Arc::clone(&self.source),
            expected: self.source_version,
            length: self.source_length,
        };
        reader.read_exact_at(output, offset)
    }

    pub(crate) fn publication_entry_count(&self) -> usize {
        self.archive.preservation_entry_count()
    }

    pub(crate) fn publication_metadata_bytes(&self) -> u64 {
        self.archive.preservation_metadata_bytes()
    }

    pub(crate) fn publication_has_zip_encrypted_entries(&self) -> bool {
        self.archive.has_encrypted_entries()
    }

    pub(crate) fn publication_member_size(&self, path: &str) -> Result<u64> {
        self.archive
            .metadata(path)
            .map(|metadata| metadata.uncompressed_size())
            .map_err(map_zip_error)
    }

    pub(crate) fn publication_max_member_size(&self) -> Result<u64> {
        let mut maximum = 0_u64;
        for path in self.archive.file_names() {
            maximum = maximum.max(self.publication_member_size(path)?);
        }
        Ok(maximum)
    }

    pub(crate) fn publication_file_names(&self) -> impl Iterator<Item = &str> {
        self.archive.file_names()
    }

    pub(crate) fn preservation_index<'archive>(
        &'archive self,
        scratch: &mut [u8],
    ) -> std::result::Result<
        soapberry_zip::PreservationIndex<'archive, SourceReader>,
        soapberry_zip::Error,
    > {
        self.archive
            .preservation_index(scratch, self.limits.archive().into_zip_limits())
    }

    fn read_entry(&self, path: &str) -> Result<Vec<u8>> {
        self.ensure_current()?;
        let result = self.archive.read(path).map_err(map_zip_error);
        match result {
            Ok(bytes) => {
                self.ensure_current()?;
                Ok(bytes)
            },
            Err(error) => match self.ensure_current() {
                Err(changed @ Error::SourceChanged { .. }) => Err(changed),
                Err(other) => Err(other),
                Ok(()) => Err(error),
            },
        }
    }
}

fn ensure_source_version(source: &dyn ReadAt, expected: SourceVersion) -> Result<()> {
    let observed = source.version()?;
    if observed != expected {
        return Err(Error::SourceChanged { expected, observed });
    }
    Ok(())
}

/// Size of the fixed part of a ZIP local file header.
const LOCAL_HEADER_FIXED: usize = 30;

/// Bytes of a `mimetype` member's local record inspected by the tolerant
/// path: the fixed header followed by the eight-byte member name.
pub(crate) const MIMETYPE_LOCAL_PREFIX: usize = LOCAL_HEADER_FIXED + b"mimetype".len();

/// The container-grammar facts of the `mimetype` member that the tolerant
/// read path accepts the way LibreOffice does.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct MimetypeMemberFacts {
    /// The member's ZIP compression method (0 for Store, 8 for Deflate), on
    /// which its local header and central record agree.
    pub(crate) compression_method: u16,
    /// The member's local-header offset declared by the central directory.
    pub(crate) local_header_offset: u64,
    /// Whether the member's local header carries an extra field.
    pub(crate) has_local_extra_field: bool,
}

/// Gather the tolerated container facts of the `mimetype` member from an
/// indexed archive.
///
/// Returns `None` when the member is absent, its local span is unbounded, its
/// local record cannot be read, is not a local file header, or names another
/// member, the local header and central record disagree about compression,
/// or a relocated member sits in an archive that does not start with a local
/// header at offset zero. None of those is a
/// tolerated deviation, so no tolerant path engages for them.
pub(crate) fn mimetype_member_facts<R: ZipReaderAt>(
    archive: &SourceIndexedArchive<R>,
    mut read_local_header: impl FnMut(u64, &mut [u8; MIMETYPE_LOCAL_PREFIX]) -> bool,
) -> Option<MimetypeMemberFacts> {
    let entry_id = archive.entry_id("mimetype")?;
    let span = archive.local_span_hint(entry_id)?;
    let stored = archive.is_stored("mimetype").ok()?;
    let mut header = [0_u8; MIMETYPE_LOCAL_PREFIX];
    // A relocated member is only a re-zip layout when the archive itself
    // starts at offset zero; a prefixed (self-extracting style) archive is a
    // different container shape that no tolerant path accepts.
    if span.offset() != 0
        && (!read_local_header(0, &mut header) || header.get(..4)? != b"PK\x03\x04")
    {
        return None;
    }
    if !read_local_header(span.offset(), &mut header) {
        return None;
    }
    // The central record must point at a local record of the same member: a
    // central `mimetype` entry aliasing another member's local header is a
    // forged archive, not a relocated member.
    if header.get(..4)? != b"PK\x03\x04"
        || header.get(26..28)? != 8_u16.to_le_bytes()
        || header.get(LOCAL_HEADER_FIXED..)? != b"mimetype"
    {
        return None;
    }
    let local_method = u16::from_le_bytes(header.get(8..10)?.try_into().ok()?);
    let extra_len = u16::from_le_bytes(header.get(28..30)?.try_into().ok()?);
    // A local header that disagrees with its central record about whether
    // the member is compressed is structural corruption, not a tolerated
    // re-zip layout; it is never reported as a repair.
    if (local_method == 0) != stored {
        return None;
    }
    Some(MimetypeMemberFacts {
        compression_method: local_method,
        local_header_offset: span.offset(),
        has_local_extra_field: extra_len != 0,
    })
}

/// Classify a manifest whose root media type is empty: 0 when the `/` entry
/// is absent, 1 when it is present with an empty `manifest:media-type`.
///
/// Returns `None` when the root media type is present, when the `mimetype`
/// member is itself empty so there is nothing to fall back to, or when the
/// manifest lists no `manifest:file-entry` at all. A document without a
/// single entry is not a manifest that merely omits its root — it is a
/// missing or foreign manifest, which stays a hard error.
fn manifest_root_fallback(manifest: &super::manifest::Manifest, mimetype: &str) -> Option<u16> {
    if !manifest.mimetype.is_empty() || mimetype.is_empty() || manifest.entries.is_empty() {
        return None;
    }
    Some(u16::from(manifest.get_media_type("/").is_some()))
}

/// Adopt the `mimetype` member's value as the manifest root media type when
/// the manifest leaves it empty, recording the repair.
///
/// This is LibreOffice's media-type fallback (`ZipPackage::parseManifest`):
/// an absent or empty root is not a conflict. Two non-empty values that
/// differ are left untouched for the caller's hard conflict check.
fn adopt_manifest_root_fallback(
    manifest: &mut super::manifest::Manifest,
    mimetype: &str,
    tolerance: &mut ToleranceReport,
) {
    if let Some(context) = manifest_root_fallback(manifest, mimetype) {
        tolerance.record(
            crate::leniency::PackageDefect::ManifestRootMediaTypeMissing,
            context,
        );
        mimetype.clone_into(&mut manifest.mimetype);
    }
}

/// Record each tolerated `mimetype` container deviation, in the order the
/// [`crate::leniency::PackageDefect`] declares them.
pub(crate) fn record_mimetype_deviations(
    tolerance: &mut ToleranceReport,
    facts: MimetypeMemberFacts,
) {
    if facts.compression_method != 0 {
        tolerance.record(
            crate::leniency::PackageDefect::MimetypeDeflated,
            facts.compression_method,
        );
    }
    if facts.has_local_extra_field {
        tolerance.record(crate::leniency::PackageDefect::MimetypeExtraField, 0);
    }
    if facts.local_header_offset != 0 {
        tolerance.record(crate::leniency::PackageDefect::MimetypeNotFirst, 0);
    }
}

/// Read bytes from a positional source through the version-checking adapter,
/// returning `false` when the read cannot complete.
fn read_source_span_at(
    source: &Arc<dyn ReadAt>,
    expected: SourceVersion,
    length: u64,
    offset: u64,
    output: &mut [u8],
) -> bool {
    let reader = SourceReader {
        source: Arc::clone(source),
        expected,
        length,
    };
    reader.read_exact_at(output, offset).is_ok()
}

/// Retry a strictly rejected archive at the owned owner's validation level,
/// engaging only for a proven `mimetype` container deviation.
///
/// The strict policy rejects a re-zipped package whose `mimetype` member is
/// not the first entry before this owner can even inspect it. The fallback
/// rebuilds the index under the `Normalized` policy — exactly what
/// [`OwnedPackage::from_bytes`] accepts — and returns the rebuilt archive
/// only when the member provably deviates in one of the ways
/// [`record_mimetype_deviations`] tolerates. A `mimetype` member at offset
/// zero means the strict failure was a local/central mismatch or an unrelated
/// strict rule, neither of which is tolerated.
fn tolerant_source_archive(
    source: &Arc<dyn ReadAt>,
    source_version: SourceVersion,
    source_length: u64,
    limits: SourceLimits,
    tolerance: &mut ToleranceReport,
) -> Result<Option<SourceIndexedArchive<SourceReader>>> {
    let mut probe = [0_u8; LOCAL_HEADER_FIXED + 8];
    if read_source_span_at(source, source_version, source_length, 0, &mut probe)
        && probe.starts_with(b"PK\x03\x04")
    {
        let name_len =
            usize::from(u16::from_le_bytes(probe[26..28].try_into().map_err(
                |_| Error::InvalidFormat("local header probe name length".to_string()),
            )?));
        if name_len == 8 && &probe[LOCAL_HEADER_FIXED..] == b"mimetype" {
            return Ok(None);
        }
    }

    let reader = SourceReader {
        source: Arc::clone(source),
        expected: source_version,
        length: source_length,
    };
    let archive = match SourceIndexedArchive::from_reader_with_policy(
        reader,
        source_length,
        limits.archive().into_zip_limits(),
        SourceArchiveValidationPolicy::Normalized,
    ) {
        Ok(archive) => archive,
        Err(_) => return Ok(None),
    };
    ensure_source_version(source.as_ref(), source_version)?;
    let Some(facts) = mimetype_member_facts(&archive, |offset, header| {
        read_source_span_at(source, source_version, source_length, offset, header)
    }) else {
        return Ok(None);
    };
    if facts.compression_method == 0
        && !facts.has_local_extra_field
        && facts.local_header_offset == 0
    {
        return Ok(None);
    }
    record_mimetype_deviations(tolerance, facts);
    Ok(Some(archive))
}

fn normalize_member_path(path: &str) -> Result<&str> {
    let normalized = path.strip_prefix('/').unwrap_or(path);
    if normalized.is_empty()
        || normalized.starts_with('/')
        || normalized.contains('\\')
        || normalized
            .as_bytes()
            .iter()
            .any(|byte| byte.is_ascii_control())
        || normalized
            .split('/')
            .any(|segment| segment.is_empty() || segment == "." || segment == "..")
    {
        return Err(Error::InvalidFormat(format!(
            "unsafe ODF package member path '{path}'"
        )));
    }
    Ok(normalized)
}

fn manifest_entry_for_path<'manifest>(
    manifest: &'manifest super::manifest::Manifest,
    path: &str,
) -> Result<Option<&'manifest super::manifest::ManifestEntry>> {
    let mut found = None;
    for (candidate, entry) in &manifest.entries {
        let matches = candidate == path
            || candidate
                .strip_prefix('/')
                .is_some_and(|candidate| !candidate.is_empty() && candidate == path);
        if matches {
            if found.is_some() {
                return Err(Error::InvalidFormat(format!(
                    "manifest contains ambiguous aliases for '{path}'"
                )));
            }
            found = Some(entry);
        }
    }
    Ok(found)
}

fn fallible_string(value: &str, resource: &'static str) -> Result<String> {
    let mut output = String::new();
    output
        .try_reserve(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.push_str(value);
    Ok(output)
}

fn resource_limit_error(observed: u64, limit: u64, scope: &'static str) -> Error {
    Error::ResourceLimit(ResourceLimit {
        resource: Resource::InputBytes,
        observed,
        limit,
        scope: Arc::from(scope),
    })
}

pub(crate) fn read_owned_input<R: Read>(
    mut reader: R,
    maximum: u64,
    scope: &'static str,
) -> Result<Vec<u8>> {
    const READ_CHUNK: usize = 64 * 1024;
    let reserve = usize::try_from(maximum.min(READ_CHUNK as u64)).map_err(|_| {
        Error::InvalidFormat("ODF owned package input exceeds platform limits".to_string())
    })?;
    let mut data = Vec::new();
    data.try_reserve_exact(reserve)
        .map_err(|source| Error::Allocation {
            resource: scope,
            source,
        })?;

    let mut chunk = [0_u8; READ_CHUNK];
    loop {
        let read = reader.read(&mut chunk)?;
        if read == 0 {
            break;
        }
        let observed = data.len().checked_add(read).ok_or_else(|| {
            Error::InvalidFormat("ODF owned package input exceeds platform limits".to_string())
        })?;
        let observed = u64::try_from(observed).map_err(|_| {
            Error::InvalidFormat("ODF owned package input exceeds platform limits".to_string())
        })?;
        if observed > maximum {
            return Err(resource_limit_error(observed, maximum, scope));
        }
        data.try_reserve_exact(read)
            .map_err(|source| Error::Allocation {
                resource: scope,
                source,
            })?;
        data.extend_from_slice(&chunk[..read]);
    }
    Ok(data)
}

fn prefer_current<T>(source: &dyn ReadAt, expected: SourceVersion, result: Result<T>) -> Result<T> {
    // The adapter checks the version before and after each physical read, but
    // a high-level operation can still return an arbitrary ZIP/parser error
    // after that read. Re-check after the operation so a stale source always
    // wins over the secondary error.
    match ensure_source_version(source, expected) {
        Err(error) => Err(error),
        Ok(()) => result,
    }
}

fn read_indexed_string_with_limit<R: ZipReaderAt>(
    archive: &SourceIndexedArchive<R>,
    path: &str,
    maximum: u64,
    resource: &'static str,
    source: &dyn ReadAt,
    expected: SourceVersion,
) -> Result<String> {
    let metadata = prefer_current(
        source,
        expected,
        archive.metadata(path).map_err(map_zip_error),
    )?;
    if metadata.uncompressed_size() > maximum {
        return Err(Error::ResourceLimit(ResourceLimit {
            resource: Resource::InputBytes,
            observed: metadata.uncompressed_size(),
            limit: maximum,
            scope: Arc::from(resource),
        }));
    }
    let text = archive.read(path).map_err(map_zip_error).and_then(|bytes| {
        String::from_utf8(bytes)
            .map_err(|error| Error::InvalidFormat(format!("Invalid UTF-8 in '{path}': {error}")))
    });
    prefer_current(source, expected, text)
}

pub(crate) fn map_zip_error(error: soapberry_zip::Error) -> Error {
    match error.into_kind() {
        ZipErrorKind::Allocation { resource, source } => Error::Allocation { resource, source },
        ZipErrorKind::LimitExceeded {
            resource,
            actual,
            maximum,
        } => zip_limit_error(resource, actual, maximum),
        ZipErrorKind::IO(io_error) => {
            if let Some(source) = io_error
                .get_ref()
                .and_then(|source| source.downcast_ref::<SourceChangedIo>())
            {
                Error::SourceChanged {
                    expected: source.expected,
                    observed: source.observed,
                }
            } else {
                Error::Io(io_error)
            }
        },
        kind => Error::InvalidFormat(soapberry_zip::Error::from(kind).to_string()),
    }
}

fn source_member_core_error<E>(error: Error) -> SourceMemberReaderError<E> {
    SourceMemberReaderError::Core {
        error,
        callback_error: None,
    }
}

fn map_source_member_reader_error<E>(
    error: soapberry_zip::office::VerifiedEntryReaderError<E>,
) -> SourceMemberReaderError<E> {
    match error {
        soapberry_zip::office::VerifiedEntryReaderError::Archive {
            error,
            callback_error,
        } => SourceMemberReaderError::Core {
            error: map_source_member_zip_error(error),
            callback_error,
        },
        soapberry_zip::office::VerifiedEntryReaderError::Transport {
            error,
            callback_error,
        } => SourceMemberReaderError::Core {
            error: map_source_member_transport_error(error),
            callback_error,
        },
        soapberry_zip::office::VerifiedEntryReaderError::Callback(error) => {
            SourceMemberReaderError::Callback(error)
        },
        _ => SourceMemberReaderError::Core {
            error: Error::InvalidFormat(
                "unrecognized verified ZIP entry-reader failure".to_string(),
            ),
            callback_error: None,
        },
    }
}

fn map_source_member_zip_error(error: soapberry_zip::Error) -> Error {
    match error.into_kind() {
        ZipErrorKind::IO(error) => map_source_member_transport_error(error),
        kind => map_zip_error(soapberry_zip::Error::from(kind)),
    }
}

fn map_source_member_transport_error(error: io::Error) -> Error {
    if let Some(source) = error
        .get_ref()
        .and_then(|source| source.downcast_ref::<SourceChangedIo>())
    {
        return Error::SourceChanged {
            expected: source.expected,
            observed: source.observed,
        };
    }
    // Preserve SourceReadIo and SourceExecutionIo wrappers. The source-backed
    // publication mapper unwraps those markers into its typed source or
    // execution failures; stripping them here would silently downgrade those
    // failures to an unclassified I/O error.
    Error::Io(error)
}

fn with_verified_member_primary_error<T, E>(
    result: std::result::Result<T, SourceMemberReaderError<E>>,
    error: Error,
) -> SourceMemberReaderError<E> {
    match result {
        Ok(_) => SourceMemberReaderError::Core {
            error,
            callback_error: None,
        },
        Err(SourceMemberReaderError::Core { callback_error, .. }) => {
            SourceMemberReaderError::Core {
                error,
                callback_error,
            }
        },
        Err(SourceMemberReaderError::Callback(callback_error)) => SourceMemberReaderError::Core {
            error,
            callback_error: Some(callback_error),
        },
    }
}

fn zip_limit_error(resource: soapberry_zip::LimitResource, actual: u64, maximum: u64) -> Error {
    let (dimension, scope) = match resource {
        soapberry_zip::LimitResource::FileCount => (Resource::Objects, "ODF ZIP file count"),
        soapberry_zip::LimitResource::MemberNameBytes => {
            (Resource::InputBytes, "ODF ZIP member name bytes")
        },
        soapberry_zip::LimitResource::MetadataBytes => {
            (Resource::InputBytes, "ODF ZIP metadata bytes")
        },
        soapberry_zip::LimitResource::CompressedSize => {
            (Resource::InputBytes, "ODF ZIP compressed bytes")
        },
        soapberry_zip::LimitResource::EntrySize => (Resource::InputBytes, "ODF ZIP entry bytes"),
        soapberry_zip::LimitResource::TotalSize => (Resource::InputBytes, "ODF ZIP total bytes"),
    };
    Error::ResourceLimit(ResourceLimit {
        resource: dimension,
        observed: actual,
        limit: maximum,
        scope: Arc::from(scope),
    })
}

fn map_owned_zip_error(error: soapberry_zip::Error) -> Error {
    match map_zip_error(error) {
        limit @ Error::ResourceLimit(_) => limit,
        error => Error::InvalidFormat(format!("Invalid ZIP archive: {error}")),
    }
}

impl OwnedPackage {
    /// Open an ODF package from a reader with the default finite limits.
    ///
    /// The reader is consumed through a `max_input_bytes + 1` guard so an
    /// oversized stream is rejected before the ZIP index is built.  The
    /// existing convenience method remains source-compatible while gaining
    /// the same bounded ingress contract as positional packages.
    pub fn from_reader<R: Read>(reader: R) -> Result<Self> {
        Self::from_reader_with_options(reader, crate::OpenOptions::new())
    }

    /// Open an ODF package from a reader under the source limits of one
    /// [`crate::OpenOptions`] envelope.
    pub fn from_reader_with_options<R: Read>(
        reader: R,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        let limits = options.source_limits_value();
        let data = read_owned_input(reader, limits.max_input_bytes(), "ODF owned package input")?;
        Self::from_bytes_with_options(data, options)
    }

    /// Open an ODF package from a reader and retain a password for lazy entry
    /// decryption, using the default finite limits.
    pub fn from_reader_with_password<R: Read>(
        reader: R,
        password: impl Into<String>,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_reader_with_zeroizing_password(reader, SourceLimits::default(), password)
    }

    /// Open an ODF package from a reader under one [`crate::OpenOptions`]
    /// envelope and retain a password for lazy entry decryption.
    pub fn from_reader_with_password_and_options<R: Read>(
        reader: R,
        password: impl Into<String>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_reader_with_zeroizing_password(reader, options.source_limits_value(), password)
    }

    pub(crate) fn from_reader_with_zeroizing_password<R: Read>(
        reader: R,
        limits: SourceLimits,
        password: Zeroizing<String>,
    ) -> Result<Self> {
        let data = read_owned_input(reader, limits.max_input_bytes(), "ODF owned package input")?;
        Self::from_bytes_with_zeroizing_password(data, limits, password)
    }

    /// Create an ODF package from bytes.
    ///
    /// # Errors
    ///
    /// Returns an error when the bytes do not form a valid ZIP archive.
    pub fn from_bytes(data: Vec<u8>) -> Result<Self> {
        Self::from_bytes_with_options(data, crate::OpenOptions::new())
    }

    /// Create an ODF package from bytes under the source limits of one
    /// [`crate::OpenOptions`] envelope.
    pub fn from_bytes_with_options(data: Vec<u8>, options: crate::OpenOptions) -> Result<Self> {
        Self::from_shared_bytes_with_options(Arc::new(data), options)
    }

    /// Adopt shared ODF package bytes without copying the archive buffer.
    ///
    /// # Errors
    ///
    /// Returns an error when the bytes do not form a valid ZIP archive.
    pub fn from_shared_bytes(data: Arc<Vec<u8>>) -> Result<Self> {
        Self::from_shared_bytes_with_policy(
            data,
            soapberry_zip::office::ArchiveValidationPolicy::Normalized,
        )
    }

    /// Adopt shared ODF package bytes under the source limits of one
    /// [`crate::OpenOptions`] envelope without copying the archive buffer.
    pub fn from_shared_bytes_with_options(
        data: Arc<Vec<u8>>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        Self::from_shared_bytes_with_policy_and_limits(
            data,
            options.source_limits_value(),
            soapberry_zip::office::ArchiveValidationPolicy::Normalized,
        )
    }

    pub(crate) fn from_prepared_bytes_or_recover_with_limits(
        data: Vec<u8>,
        limits: SourceLimits,
    ) -> std::result::Result<Self, Vec<u8>> {
        let data = Arc::new(data);
        match Self::from_shared_bytes_with_strict_policy_and_limits(Arc::clone(&data), limits) {
            Ok(package) => Ok(package),
            Err(_error) => {
                let Some(data) = Arc::into_inner(data) else {
                    unreachable!("failed ODF preparation must release its temporary source handle")
                };
                Err(data)
            },
        }
    }

    /// Build an owned package at the ordinary `Normalized` validation level,
    /// preserving ownership of the input on rejection.
    ///
    /// This is the tolerant counterpart of
    /// [`Self::from_prepared_bytes_or_recover_with_limits`] used when a
    /// re-zipped `mimetype` member keeps strict preparation from engaging.
    pub(crate) fn from_shared_bytes_or_recover_with_limits(
        data: Vec<u8>,
        limits: SourceLimits,
    ) -> std::result::Result<Self, Vec<u8>> {
        let data = Arc::new(data);
        match Self::from_shared_bytes_with_options(
            Arc::clone(&data),
            crate::OpenOptions::new().source_limits(limits),
        ) {
            Ok(package) => Ok(package),
            Err(_error) => {
                let Some(data) = Arc::into_inner(data) else {
                    unreachable!("failed ODF preparation must release its temporary source handle")
                };
                Err(data)
            },
        }
    }

    fn from_shared_bytes_with_policy(
        data: Arc<Vec<u8>>,
        policy: soapberry_zip::office::ArchiveValidationPolicy,
    ) -> Result<Self> {
        Self::from_shared_bytes_with_policy_and_limits(data, SourceLimits::default(), policy)
    }

    fn from_shared_bytes_with_policy_and_limits(
        data: Arc<Vec<u8>>,
        limits: SourceLimits,
        policy: soapberry_zip::office::ArchiveValidationPolicy,
    ) -> Result<Self> {
        let data_length = u64::try_from(data.len()).map_err(|_| {
            Error::InvalidFormat("ODF package length exceeds ZIP reader limits".to_string())
        })?;
        if data_length > limits.max_input_bytes() {
            return Err(resource_limit_error(
                data_length,
                limits.max_input_bytes(),
                "ODF owned package input",
            ));
        }
        #[cfg(test)]
        package::note_index_build();
        let index = Arc::new(
            soapberry_zip::office::IndexedArchive::from_reader_with_policy(
                Arc::clone(&data),
                data_length,
                limits.archive().into_zip_limits(),
                policy,
            )
            .map_err(map_owned_zip_error)?,
        );
        // A `mimetype` member whose container deviates from the first-stored
        // grammar (re-zipped packages) is read by name like any other member;
        // accept it the way LibreOffice does and record the deviation.
        let mut tolerance = ToleranceReport::default();
        if let Some(facts) = mimetype_member_facts(&index, |offset, header| {
            usize::try_from(offset)
                .ok()
                .and_then(|start| data.get(start..start.checked_add(MIMETYPE_LOCAL_PREFIX)?))
                .is_some_and(|bytes| {
                    header.copy_from_slice(bytes);
                    true
                })
        }) {
            record_mimetype_deviations(&mut tolerance, facts);
        }
        let mut package = Self {
            data,
            index,
            password: None,
            limits,
            strict_package: matches!(
                policy,
                soapberry_zip::office::ArchiveValidationPolicy::StrictPackage
            ),
            tolerance,
            meta: Arc::default(),
        };
        // A manifest without a usable root media type falls back to the
        // `mimetype` member; every borrowed view adopts
        // it in `Package::from_archive`, and the open records it once here.
        // A package whose manifest cannot be read is left for the borrowed
        // view to reject exactly as before.
        let root_fallback = match package.package() {
            Ok(borrowed) => borrowed.manifest_root_fallback,
            // Propagate a disabled feature even when callers defer reading XML.
            #[cfg(not(feature = "encryption"))]
            Err(error @ Error::Refused(_)) => return Err(error),
            Err(_) => None,
        };
        if let Some(context) = root_fallback {
            package.tolerance.record(
                crate::leniency::PackageDefect::ManifestRootMediaTypeMissing,
                context,
            );
        }
        Ok(package)
    }

    pub(crate) fn from_shared_bytes_with_strict_policy_and_limits(
        data: Arc<Vec<u8>>,
        limits: SourceLimits,
    ) -> Result<Self> {
        Self::from_shared_bytes_with_policy_and_limits(
            data,
            limits,
            soapberry_zip::office::ArchiveValidationPolicy::StrictPackage,
        )
    }

    /// Open ODF bytes and retain a password for lazy entry decryption.
    ///
    /// # Errors
    ///
    /// Returns an error when the bytes do not form a valid ZIP archive.
    pub fn from_bytes_with_password(data: Vec<u8>, password: impl Into<String>) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_bytes_with_zeroizing_password(data, SourceLimits::default(), password)
    }

    /// Open ODF bytes under one [`crate::OpenOptions`] envelope and retain a
    /// password for lazy entry decryption.
    pub fn from_bytes_with_password_and_options(
        data: Vec<u8>,
        password: impl Into<String>,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        let password = zeroizing_password(password);
        Self::from_bytes_with_zeroizing_password(data, options.source_limits_value(), password)
    }

    pub(crate) fn from_bytes_with_zeroizing_password(
        data: Vec<u8>,
        limits: SourceLimits,
        password: Zeroizing<String>,
    ) -> Result<Self> {
        Self::from_shared_bytes_with_policy_and_limits(
            Arc::new(data),
            limits,
            soapberry_zip::office::ArchiveValidationPolicy::Normalized,
        )
        .map(|mut package| {
            package.password = Some(password);
            package
        })
    }

    /// Get a borrowed [`Package`] for accessing archive contents.
    ///
    /// # Errors
    ///
    /// Returns an error when the archive MIME type or manifest cannot be
    /// decoded.
    pub fn package(&self) -> Result<Package<'_>> {
        let password = self.password.as_ref().map(|password| password.as_str());
        let archive = Archive::from_prepared(Arc::clone(&self.index));
        let meta = match self.meta.get() {
            Some(meta) => Arc::clone(meta),
            None => {
                let meta = Arc::new(Package::read_meta(
                    &archive,
                    self.limits,
                    password.is_some(),
                )?);
                Arc::clone(self.meta.get_or_init(|| meta))
            },
        };
        Ok(Package::from_meta(archive, password, &meta))
    }

    /// Get the underlying data.
    #[must_use]
    pub fn into_inner(self) -> Vec<u8> {
        let Self {
            data,
            index,
            password: _,
            limits: _,
            strict_package: _,
            tolerance: _,
            meta: _,
        } = self;
        match Arc::try_unwrap(index) {
            Ok(index) => {
                drop(data);
                match Arc::try_unwrap(index.into_zip_archive().into_inner()) {
                    Ok(data) => data,
                    Err(data) => (*data).clone(),
                }
            },
            Err(index) => {
                drop(index);
                Arc::try_unwrap(data).unwrap_or_else(|data| (*data).clone())
            },
        }
    }

    /// Get a reference to the underlying data.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        self.data.as_slice()
    }

    /// Clone the shared handle to the exact archive allocation.
    #[must_use]
    pub fn shared_bytes(&self) -> Arc<Vec<u8>> {
        Arc::clone(&self.data)
    }

    /// Return the finite limits retained by this package owner.
    #[must_use]
    pub const fn limits(&self) -> SourceLimits {
        self.limits
    }

    /// Everything a tolerant read repaired while this package was opened.
    ///
    /// An empty report means the package conformed; see
    /// [`crate::leniency::ToleranceReport`]. A family facade adopting this
    /// owner carries the report onto its own document handle.
    #[inline]
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance
    }

    /// Clone the immutable archive/index handles without retaining a
    /// decryption credential. Snapshot owners use this when the credential is
    /// intentionally scoped to the opening document and must not become part
    /// of a public, cloneable snapshot.
    #[doc(hidden)]
    pub fn clone_without_password(&self) -> Self {
        Self {
            data: Arc::clone(&self.data),
            index: Arc::clone(&self.index),
            password: None,
            limits: self.limits,
            strict_package: self.strict_package,
            tolerance: self.tolerance.clone(),
            meta: Arc::clone(&self.meta),
        }
    }

    /// Return whether any ZIP member declares traditional ZIP encryption.
    ///
    /// This is separate from ODF manifest encryption.  Both classifications
    /// must be considered before a writer rebuilds an owned package because a
    /// ZIP-encrypted member cannot be copied through the ordinary ODF writer.
    #[must_use]
    pub fn has_zip_encrypted_entries(&self) -> bool {
        self.index.has_encrypted_entries()
    }

    /// Return the central-directory facts retained by a strict prepared
    /// archive.  This is hidden ODF detector plumbing; no ZIP record crosses
    /// the package boundary and no archive pass is performed here.
    pub(crate) fn prepared_catalog_facts(&self, marker: &str) -> PreparedCatalogFacts {
        PreparedCatalogFacts {
            canonical_names: self.strict_package,
            // Every successful indexed construction rejects duplicate
            // normalized names.  Strict preparation additionally proves the
            // raw spelling is canonical.
            duplicate_free: true,
            all_local_spans_bounded: self.index.all_local_spans_bounded(),
            has_data_descriptor_entries: self.index.has_data_descriptor_entries(),
            has_zip64_metadata: self.index.has_zip64_metadata(),
            has_encrypted_entries: self.index.has_encrypted_entries(),
            archive_end_offset: self.index.archive_end_offset(),
            exact_catalog_marker: self
                .index
                .file_names()
                .any(|name| name.eq_ignore_ascii_case(marker)),
        }
    }

    /// Return a stable identity for the retained archive index.
    #[doc(hidden)]
    #[must_use]
    pub fn prepared_index_identity(&self) -> usize {
        Arc::as_ptr(&self.index) as usize
    }

    // Convenience methods that delegate to Package

    /// Get the MIME type from the mimetype file.
    ///
    /// # Errors
    ///
    /// Returns an error when the package metadata cannot be decoded.
    pub fn mimetype(&self) -> Result<String> {
        let package = self.package()?;
        Ok(package.mimetype().to_string())
    }

    /// Get a file from the package by path.
    ///
    /// # Errors
    ///
    /// Returns an error when the package metadata, requested entry, or entry
    /// decryption is invalid.
    pub fn get_file(&self, path: &str) -> Result<Vec<u8>> {
        let package = self.package()?;
        package.get_file(path)
    }

    /// Check if a file exists in the package.
    ///
    /// # Errors
    ///
    /// Returns an error when the package metadata cannot be decoded.
    pub fn has_file(&self, path: &str) -> Result<bool> {
        let package = self.package()?;
        Ok(package.has_file(path))
    }

    /// Check whether a package member uses ZIP Store compression.
    pub fn is_stored(&self, path: &str) -> Result<bool> {
        self.index
            .is_stored(path)
            .map_err(|error| Error::InvalidFormat(error.to_string()))
    }

    /// List all files in the package.
    ///
    /// # Errors
    ///
    /// Returns an error when the package metadata cannot be decoded.
    pub fn files(&self) -> Result<Vec<String>> {
        let package = self.package()?;
        package.files()
    }

    /// Get all embedded media files from the package.
    ///
    /// # Errors
    ///
    /// Returns an error when the package metadata cannot be decoded.
    pub fn media_files(&self) -> Result<Vec<String>> {
        let package = self.package()?;
        package.media_files()
    }

    /// Read inert document and macro signature metadata from the package.
    ///
    /// This does not verify cryptographic signatures or execute macro content.
    ///
    /// # Errors
    ///
    /// Returns an error when the package or its signature metadata cannot be
    /// decoded.
    pub fn digital_signatures(&self) -> Result<crate::signature::DigitalSignatures> {
        self.package()?.digital_signatures()
    }

    /// Cryptographically verify document signatures without making any PKI trust claim.
    ///
    /// # Errors
    ///
    /// Returns an error when the package or its signature metadata cannot be
    /// decoded or verified.
    pub fn verify_document_signatures(
        &self,
    ) -> Result<Vec<crate::signature::SignatureVerification>> {
        crate::signature::verify_package(&self.data)
    }
}

impl<'data> Package<'data> {
    /// Create a new [`Package`] from a byte slice.
    ///
    /// # Errors
    ///
    /// Returns an error when the archive MIME type or manifest cannot be
    /// decoded.
    pub fn new(data: &'data [u8]) -> Result<Self> {
        Self::new_with_password(data, None)
    }

    fn new_with_password(data: &'data [u8], password: Option<&'data str>) -> Result<Self> {
        let archive = Archive::new(data, ArchiveLimits::default())?;

        Self::from_archive(archive, password, SourceLimits::default())
    }

    fn from_archive(
        archive: Archive<'data>,
        password: Option<&'data str>,
        limits: SourceLimits,
    ) -> Result<Self> {
        let meta = Self::read_meta(&archive, limits, password.is_some())?;
        Ok(Self::from_meta(archive, password, &meta))
    }

    fn from_meta(
        archive: Archive<'data>,
        password: Option<&'data str>,
        meta: &PackageMeta,
    ) -> Self {
        Self {
            archive,
            manifest: Arc::clone(&meta.manifest),
            mimetype: meta.mimetype.clone(),
            password,
            manifest_root_fallback: meta.manifest_root_fallback,
        }
    }

    fn read_meta(
        archive: &Archive<'data>,
        limits: SourceLimits,
        has_password: bool,
    ) -> Result<PackageMeta> {
        // Read MIME type from mimetype file
        let mimetype = archive
            .read_string_with_limit(
                "mimetype",
                limits.max_mimetype_bytes(),
                "ODF mimetype bytes",
            )
            .map_err(|error| match error {
                limit @ Error::ResourceLimit(_) => limit,
                error => {
                    Error::InvalidFormat(format!("No mimetype file found in ODF package: {error}"))
                },
            })?
            .trim()
            .to_string();

        // Parse the manifest
        let mut manifest = super::manifest::Manifest::for_package(
            &archive
                .read_manifest_xml_bounded(limits.max_manifest_bytes(), "ODF manifest bytes")?,
            has_password,
        )?;
        // An absent or empty manifest root media type falls back to the
        // `mimetype` member. The owning
        // `OwnedPackage` records the repair once at open.
        let root_fallback = manifest_root_fallback(&manifest, &mimetype);
        if root_fallback.is_some() {
            manifest.mimetype.clone_from(&mimetype);
        }

        Ok(PackageMeta {
            mimetype,
            manifest: Arc::new(manifest),
            manifest_root_fallback: root_fallback,
        })
    }

    /// Get the MIME type from the mimetype file.
    #[must_use]
    pub fn mimetype(&self) -> &str {
        &self.mimetype
    }

    /// Get a file from the package by path.
    ///
    /// # Errors
    ///
    /// Returns an error when the entry does not exist, does not meet encrypted
    /// package requirements, or cannot be decrypted.
    pub fn get_file(&self, path: &str) -> Result<Vec<u8>> {
        let path = normalize_member_path(path)?;
        let Some(entry) = manifest_entry_for_path(&self.manifest, path)? else {
            return self.archive.read(path).map_err(|error| match error {
                limit @ Error::ResourceLimit(_) => limit,
                error => Error::InvalidFormat(format!("File not found: {path}: {error}")),
            });
        };
        let Some(encryption) = &entry.encryption else {
            return self.archive.read(path).map_err(|error| match error {
                limit @ Error::ResourceLimit(_) => limit,
                error => Error::InvalidFormat(format!("File not found: {path}: {error}")),
            });
        };
        super::encryption::require_support(crate::error::ENCRYPTED_OPEN)?;
        if !self.archive.is_stored(path).map_err(|error| match error {
            limit @ Error::ResourceLimit(_) => limit,
            error => Error::InvalidFormat(format!(
                "Unable to inspect encrypted ODF entry '{path}': {error}"
            )),
        })? {
            return Err(Error::InvalidFormat(format!(
                "Encrypted ODF entry '{path}' must use ZIP Store"
            )));
        }
        let password = self
            .password
            .ok_or_else(|| Error::Refused(password_required(path)))?;
        let size = entry.size.ok_or_else(|| {
            Error::InvalidFormat(format!(
                "Encrypted ODF entry '{path}' has no plaintext size"
            ))
        })?;
        super::encryption::validate_plaintext_size(size)?;
        let bytes = self.archive.read(path).map_err(|error| match error {
            limit @ Error::ResourceLimit(_) => limit,
            error => Error::InvalidFormat(format!("File not found: {path}: {error}")),
        })?;
        super::encryption::decrypt_entry(&bytes, password, encryption, size)
    }

    /// Check if a file exists in the package.
    #[must_use]
    pub fn has_file(&self, path: &str) -> bool {
        self.archive.contains(path)
    }

    /// Check whether a package member uses ZIP Store compression.
    pub fn is_stored(&self, path: &str) -> Result<bool> {
        self.archive.is_stored(path)
    }

    /// Return the declared size of one member after ODF materialization
    /// without reading or decompressing its payload.
    ///
    /// For an encrypted entry this returns the manifest's declared plaintext
    /// size. For an unencrypted entry it returns the ZIP central-directory
    /// declaration. Both values are attacker-controlled metadata and are not
    /// proof of the decoded length.
    pub fn member_materialized_size(&self, path: &str) -> Result<Option<u64>> {
        let path = normalize_member_path(path)?;
        if !self.archive.contains(path) {
            return Ok(None);
        }
        let zip_size = self.archive.metadata(path)?.uncompressed_size();
        let Some(entry) = manifest_entry_for_path(&self.manifest, path)? else {
            return Ok(Some(zip_size));
        };
        if entry.encryption.is_some() {
            let size = entry.size.ok_or_else(|| {
                Error::InvalidFormat(format!(
                    "Encrypted ODF entry '{path}' has no plaintext size"
                ))
            })?;
            return Ok(Some(size));
        }
        Ok(Some(zip_size))
    }

    /// Get the manifest.
    #[must_use]
    pub fn manifest(&self) -> &super::manifest::Manifest {
        &self.manifest
    }

    /// List all files in the package.
    ///
    /// # Errors
    ///
    /// Returns an error if the archive cannot enumerate its entries.
    pub fn files(&self) -> Result<Vec<String>> {
        Ok(self.archive.file_names().map(String::from).collect())
    }

    /// Get all embedded media files (images, etc.) from the package.
    ///
    /// This returns paths to all files in the Pictures/ directory and other media directories.
    ///
    /// # Errors
    ///
    /// Returns an error if the archive cannot enumerate its entries.
    pub fn media_files(&self) -> Result<Vec<String>> {
        let all_files = self.files()?;
        Ok(all_files
            .into_iter()
            .filter(|path| package::is_media_path(path))
            .collect())
    }

    /// Check if the package contains any media files.
    ///
    /// # Errors
    ///
    /// Returns an error if the archive cannot enumerate its entries.
    pub fn has_media(&self) -> Result<bool> {
        Ok(!self.media_files()?.is_empty())
    }

    /// Read inert document and macro signature metadata from the package.
    ///
    /// This does not verify cryptographic signatures or execute macro content.
    ///
    /// # Errors
    ///
    /// Returns an error when the package or its signature metadata cannot be
    /// decoded.
    pub fn digital_signatures(&self) -> Result<crate::signature::DigitalSignatures> {
        use crate::signature::{
            DOCUMENT_SIGNATURE_PATH, MACRO_SIGNATURE_PATH, parse_signature_container,
        };

        let mut result = crate::signature::DigitalSignatures::default();
        if self.has_file(DOCUMENT_SIGNATURE_PATH) {
            result.document_signatures =
                parse_signature_container(&self.get_file(DOCUMENT_SIGNATURE_PATH)?)?;
        }
        if self.has_file(MACRO_SIGNATURE_PATH) {
            result.macro_signatures =
                parse_signature_container(&self.get_file(MACRO_SIGNATURE_PATH)?)?;
        }
        Ok(result)
    }
}

impl package::PackageLookup for Package<'_> {
    fn has_file(&self, path: &str) -> bool {
        self.has_file(path)
    }

    fn media_type(&self, path: &str) -> Option<&str> {
        self.manifest.get_media_type(path)
    }
}

impl package::PackageLookup for SourceBackedPackage {
    fn has_file(&self, path: &str) -> bool {
        self.archive.contains(path)
    }

    fn media_type(&self, path: &str) -> Option<&str> {
        self.manifest.get_media_type(path)
    }
}

#[cfg(test)]
#[allow(
    clippy::unwrap_used,
    reason = "Test fixtures use infallible ZIP setup operations so assertions can focus on package behavior."
)]
mod tests {
    use super::*;
    use crate::core::{PackageWriter, Profile};
    use std::io::{Cursor, Read};
    use std::sync::atomic::{AtomicBool, AtomicU64, AtomicUsize, Ordering};

    // Helper function to create a minimal ODF package (ZIP with mimetype and manifest)
    fn create_test_odf_package(mimetype: &str) -> Vec<u8> {
        use std::io::Write;

        let mut zip_buffer = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut zip_buffer));
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);

            // Write mimetype file (must be first and uncompressed for ODF)
            zip.start_file("mimetype", options).unwrap();
            zip.write_all(mimetype.as_bytes()).unwrap();

            // Write manifest.xml
            let manifest_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
    <manifest:file-entry manifest:full-path="/" manifest:media-type="{mimetype}"/>
    <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
    <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
    <manifest:file-entry manifest:full-path="Pictures/image.png" manifest:media-type="image/png"/>
</manifest:manifest>"#
            );
            zip.start_file("META-INF/manifest.xml", options).unwrap();
            zip.write_all(manifest_xml.as_bytes()).unwrap();

            // Write content.xml
            zip.start_file("content.xml", options).unwrap();
            zip.write_all(b"<office:document-content/>").unwrap();

            // Write styles.xml
            zip.start_file("styles.xml", options).unwrap();
            zip.write_all(b"<office:document-styles/>").unwrap();

            // Write a picture
            zip.start_file("Pictures/image.png", options).unwrap();
            zip.write_all(b"PNG\x89\x50\x4e\x47\x0d\x0a\x1a\x0a")
                .unwrap();

            zip.finish().unwrap();
        }
        zip_buffer
    }

    fn create_manifest_location_package(
        canonical: Option<&[u8]>,
        legacy: Option<&[u8]>,
    ) -> Vec<u8> {
        use std::io::Write;

        let mut zip_buffer = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut zip_buffer));
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            zip.start_file("mimetype", options).unwrap();
            zip.write_all(b"application/vnd.oasis.opendocument.text")
                .unwrap();
            if let Some(manifest) = canonical {
                zip.start_file("META-INF/manifest.xml", options).unwrap();
                zip.write_all(manifest).unwrap();
            }
            if let Some(manifest) = legacy {
                zip.start_file("manifest.xml", options).unwrap();
                zip.write_all(manifest).unwrap();
            }
            zip.finish().unwrap();
        }
        zip_buffer
    }

    fn valid_manifest_xml(extra_entry: Option<&str>) -> Vec<u8> {
        let extra_entry = extra_entry.map_or_else(String::new, |path| {
            format!(r#"<m:file-entry m:full-path="{path}" m:media-type="text/plain"/>"#)
        });
        format!(
            r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/>{extra_entry}</m:manifest>"#
        )
        .into_bytes()
    }

    fn create_test_ods_package() -> Vec<u8> {
        create_test_odf_package("application/vnd.oasis.opendocument.spreadsheet")
    }

    fn create_test_odp_package() -> Vec<u8> {
        create_test_odf_package("application/vnd.oasis.opendocument.presentation")
    }

    struct CountingSource {
        bytes: Arc<Vec<u8>>,
        reads: AtomicUsize,
        revision: AtomicU64,
        mutate_on_read: AtomicBool,
        forbidden_range: std::sync::Mutex<Option<(u64, u64)>>,
        forbidden_reads: AtomicUsize,
    }

    impl CountingSource {
        fn new(bytes: Vec<u8>) -> Arc<Self> {
            Arc::new(Self {
                bytes: Arc::new(bytes),
                reads: AtomicUsize::new(0),
                revision: AtomicU64::new(0),
                mutate_on_read: AtomicBool::new(false),
                forbidden_range: std::sync::Mutex::new(None),
                forbidden_reads: AtomicUsize::new(0),
            })
        }

        fn read_count(&self) -> usize {
            self.reads.load(Ordering::Relaxed)
        }

        fn bump_version(&self) {
            self.revision.fetch_add(1, Ordering::Relaxed);
        }

        fn mutate_next_read(&self) {
            self.mutate_on_read.store(true, Ordering::Relaxed);
        }

        fn forbid_range(&self, range: (u64, u64)) {
            *self.forbidden_range.lock().unwrap() = Some(range);
        }

        fn forbidden_read_count(&self) -> usize {
            self.forbidden_reads.load(Ordering::Relaxed)
        }
    }

    impl ReadAt for CountingSource {
        fn len(&self) -> io::Result<u64> {
            Ok(self.bytes.len() as u64)
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            self.reads.fetch_add(1, Ordering::Relaxed);
            if let Some((start, end)) = *self.forbidden_range.lock().unwrap() {
                let requested_end = offset.saturating_add(output.len() as u64);
                if offset < end && requested_end > start {
                    self.forbidden_reads.fetch_add(1, Ordering::Relaxed);
                    return Err(io::Error::other("test payload range was read"));
                }
            }
            let Ok(start) = usize::try_from(offset) else {
                return Ok(0);
            };
            let Some(input) = self.bytes.get(start..) else {
                return Ok(0);
            };
            let count = input.len().min(output.len());
            output[..count].copy_from_slice(&input[..count]);
            if self.mutate_on_read.swap(false, Ordering::Relaxed) {
                self.bump_version();
            }
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            Ok(SourceVersion::new(
                0x4f44_462d_5445_5354,
                self.revision.load(Ordering::Relaxed),
            ))
        }
    }

    #[test]
    fn source_backed_open_is_lazy_for_unselected_payloads() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let source = CountingSource::new(data);
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();
        let after_open = source.read_count();

        assert!(package.has_file("Pictures/image.png").unwrap());
        assert_eq!(source.read_count(), after_open);
        assert_eq!(
            package.get_file("Pictures/image.png").unwrap(),
            b"PNG\x89\x50\x4e\x47\x0d\x0a\x1a\x0a"
        );
        assert!(source.read_count() > after_open);
    }

    #[test]
    fn source_backed_preservation_index_uses_retained_zip_limits() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let source = CountingSource::new(data);
        let mut package = SourceBackedPackage::from_read_at(source).unwrap();
        let original_limits = package.limits;
        package.limits = SourceLimits::builder()
            .max_archive_metadata_bytes(1)
            .unwrap()
            .build()
            .unwrap();

        let mut scratch = vec![0; soapberry_zip::RECOMMENDED_BUFFER_SIZE];
        let error = match package.preservation_index(&mut scratch) {
            Ok(_) => panic!("preservation index exceeded no retained metadata limit"),
            Err(error) => error,
        };
        assert!(matches!(
            error.kind(),
            soapberry_zip::ErrorKind::LimitExceeded { .. }
        ));

        package.limits = original_limits;
        assert!(package.preservation_index(&mut scratch).is_ok());
    }

    #[test]
    fn source_backed_materialized_member_size_is_metadata_only_and_safe() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let source = CountingSource::new(data);
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();
        let after_open = source.read_count();

        let zip_size = package.member_uncompressed_size("content.xml").unwrap();
        assert!(zip_size.is_some());
        assert_eq!(
            package.member_materialized_size("content.xml").unwrap(),
            zip_size
        );
        assert_eq!(
            package.member_materialized_size("missing.bin").unwrap(),
            None
        );
        assert!(matches!(
            package.member_materialized_size("../content.xml"),
            Err(Error::InvalidFormat(_))
        ));
        assert_eq!(source.read_count(), after_open);
    }

    #[cfg(feature = "encryption")]
    #[test]
    fn source_backed_materialized_member_size_uses_encrypted_plaintext_metadata() {
        let plaintext = b"<office:document-content/>";
        let mut writer = PackageWriter::new(crate::core::StreamingArchiveLimits::default());
        writer
            .set_mimetype("application/vnd.oasis.opendocument.text")
            .unwrap();
        writer
            .set_encryption("source-password", Profile::compatible())
            .unwrap();
        writer.add_file("content.xml", plaintext).unwrap();
        let data = writer.finish_to_bytes().unwrap();

        let source = CountingSource::new(data);
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();
        let after_open = source.read_count();
        assert_eq!(
            package.member_materialized_size("content.xml").unwrap(),
            Some(u64::try_from(plaintext.len()).unwrap())
        );
        assert_eq!(source.read_count(), after_open);
    }

    #[cfg(feature = "encryption")]
    #[test]
    fn source_backed_encrypted_preflight_rejects_without_payload_read() {
        let mut writer = PackageWriter::new(crate::core::StreamingArchiveLimits::default());
        writer
            .set_mimetype("application/vnd.oasis.opendocument.text")
            .unwrap();
        writer
            .set_encryption("source-password", Profile::compatible())
            .unwrap();
        writer
            .add_file(
                "content.xml",
                b"<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\"><office:body><office:text/></office:body></office:document-content>",
            )
            .unwrap();
        let data = writer.finish_to_bytes().unwrap();

        let source = CountingSource::new(data);
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();
        let after_open = source.read_count();
        assert!(matches!(
            package.get_file("content.xml"),
            Err(Error::Refused(reason)) if reason == password_required("content.xml")
        ));
        assert_eq!(source.read_count(), after_open);
    }

    fn oversized_encrypted_package(path: &str) -> Vec<u8> {
        use std::io::Write;

        let oversized = 512_u64 * 1024 * 1024 + 1;
        let manifest = format!(
            r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/><m:file-entry m:full-path="{path}" m:media-type="text/xml" m:size="{oversized}"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:start-key-generation m:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" m:key-size="32"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#
        );
        let mut data = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut data));
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            zip.start_file("mimetype", options).unwrap();
            zip.write_all(b"application/vnd.oasis.opendocument.text")
                .unwrap();
            zip.start_file("META-INF/manifest.xml", options).unwrap();
            zip.write_all(manifest.as_bytes()).unwrap();
            zip.start_file(path, options).unwrap();
            zip.write_all(b"ciphertext").unwrap();
            zip.finish().unwrap();
        }

        data
    }

    #[cfg(not(feature = "encryption"))]
    #[test]
    fn encrypted_packages_report_the_missing_feature_before_payload_access() {
        let data = oversized_encrypted_package("content.xml");
        let partial = oversized_encrypted_package("attachment.bin");
        let owned = OwnedPackage::from_bytes(partial.clone()).unwrap();
        let source = SourceBackedPackage::from_read_at(CountingSource::new(partial)).unwrap();
        for error in [
            owned.get_file("attachment.bin").err(),
            source.get_file("attachment.bin").err(),
            Package::new(&data).err(),
            OwnedPackage::from_bytes(data.clone()).err(),
            OwnedPackage::from_bytes_with_password(data.clone(), "pw").err(),
            SourceBackedPackage::from_read_at(CountingSource::new(data.clone())).err(),
            SourceBackedPackage::from_read_at_with_password(CountingSource::new(data), "pw").err(),
            PackageWriter::new(crate::core::StreamingArchiveLimits::default())
                .set_encryption("pw", Profile::compatible())
                .err(),
        ] {
            assert!(
                matches!(error, Some(Error::Refused(ref refusal))
                if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedOperation
                    && refusal.reason().contains("`encryption`")),
                "{error:?}"
            );
        }
    }

    #[cfg(feature = "encryption")]
    #[test]
    fn source_backed_encrypted_plaintext_ceiling_is_checked_before_payload_read() {
        let data = oversized_encrypted_package("content.xml");
        let source = CountingSource::new(data);
        let package =
            SourceBackedPackage::from_read_at_with_password(source.clone(), "source-password")
                .unwrap();
        let after_open = source.read_count();
        assert!(matches!(
            package.get_file("content.xml"),
            Err(Error::InvalidFormat(message)) if message.contains("exceeding the limit")
        ));
        assert_eq!(source.read_count(), after_open);
    }

    #[test]
    fn source_backed_selected_read_defers_crc_validation() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let marker = b"PNG\x89\x50\x4e\x47\x0d\x0a\x1a\x0a";
        let offset = data
            .windows(marker.len())
            .position(|window| window == marker)
            .unwrap();
        let mut corrupted = data;
        corrupted[offset] ^= 0x01;

        let source = CountingSource::new(corrupted);
        let package = SourceBackedPackage::from_read_at(source).unwrap();
        assert!(package.get_file("Pictures/image.png").is_err());
    }

    #[test]
    fn source_backed_rejects_stale_sources_before_and_during_reads() {
        let source = CountingSource::new(create_test_odf_package(
            "application/vnd.oasis.opendocument.text",
        ));
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();

        source.bump_version();
        assert!(matches!(
            package.get_file("content.xml"),
            Err(Error::SourceChanged { .. })
        ));

        let source = CountingSource::new(create_test_odf_package(
            "application/vnd.oasis.opendocument.text",
        ));
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();
        source.mutate_next_read();
        assert!(matches!(
            package.get_file("content.xml"),
            Err(Error::SourceChanged { .. })
        ));
    }

    #[test]
    fn source_backed_member_errors_preserve_current_errors_and_stale_precedence() {
        let source = CountingSource::new(create_test_odf_package(
            "application/vnd.oasis.opendocument.text",
        ));
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();

        for operation in [
            package.has_file("../content.xml"),
            package.is_stored("../content.xml"),
            package.get_file("../content.xml").map(|_| true),
            package
                .member_uncompressed_size("../content.xml")
                .map(|_| true),
            package
                .member_materialized_size("../content.xml")
                .map(|_| true),
        ] {
            assert!(matches!(operation, Err(Error::InvalidFormat(_))));
        }

        source.bump_version();
        assert!(matches!(
            package.has_file("../content.xml"),
            Err(Error::SourceChanged { .. })
        ));
        assert!(matches!(
            package.is_stored("../content.xml"),
            Err(Error::SourceChanged { .. })
        ));
        assert!(matches!(
            package.get_file("../content.xml"),
            Err(Error::SourceChanged { .. })
        ));
        assert!(matches!(
            package.member_uncompressed_size("../content.xml"),
            Err(Error::SourceChanged { .. })
        ));
        assert!(matches!(
            package.member_materialized_size("../content.xml"),
            Err(Error::SourceChanged { .. })
        ));
    }

    #[cfg(feature = "encryption")]
    #[test]
    fn encrypted_member_errors_preserve_stale_precedence() {
        let mut writer = PackageWriter::new(crate::core::StreamingArchiveLimits::default());
        writer
            .set_mimetype("application/vnd.oasis.opendocument.text")
            .unwrap();
        writer
            .set_encryption("source-password", Profile::compatible())
            .unwrap();
        writer
            .add_file("content.xml", b"<office:document-content/>")
            .unwrap();
        let encrypted = writer.finish_to_bytes().unwrap();
        let source = CountingSource::new(encrypted);
        let package = SourceBackedPackage::from_read_at(source.clone()).unwrap();
        assert!(matches!(
            package.get_file("content.xml"),
            Err(Error::Refused(reason)) if reason == password_required("content.xml")
        ));
        source.bump_version();
        assert!(matches!(
            package.get_file("content.xml"),
            Err(Error::SourceChanged { .. })
        ));
    }

    #[test]
    fn source_backed_enforces_exact_source_ceiling_and_materializes() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let source = CountingSource::new(data.clone());
        let limits = input_limits(u64::try_from(data.len() - 1).unwrap());
        assert!(
            SourceBackedPackage::from_read_at_with_options(
                source,
                crate::OpenOptions::new().source_limits(limits)
            )
            .is_err()
        );

        let limits = input_limits(u64::try_from(data.len()).unwrap());
        let source = CountingSource::new(data.clone());
        let package = SourceBackedPackage::from_read_at_with_options(
            source,
            crate::OpenOptions::new().source_limits(limits),
        )
        .unwrap();
        let materialized = package.materialize().unwrap();
        assert_eq!(materialized.as_bytes(), data.as_slice());
        assert_eq!(materialized.limits(), limits);
    }

    #[cfg(any(unix, windows))]
    #[test]
    fn source_backed_path_accepts_exact_limit_and_rejects_max_plus_one() {
        static NEXT_PATH_ID: AtomicU64 = AtomicU64::new(0);

        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let path = std::env::temp_dir().join(format!(
            "litchi-odf-owned-limits-{}-{}.odt",
            std::process::id(),
            NEXT_PATH_ID.fetch_add(1, Ordering::Relaxed),
        ));
        std::fs::write(&path, &data).unwrap();
        let exact = input_limits(u64::try_from(data.len()).unwrap());
        assert!(
            SourceBackedPackage::from_path_with_options(
                &path,
                crate::OpenOptions::new().source_limits(exact)
            )
            .is_ok()
        );
        assert!(
            SourceBackedPackage::from_path_with_password_and_options(
                &path,
                "password",
                crate::OpenOptions::new().source_limits(exact)
            )
            .is_ok()
        );

        let too_small = input_limits(exact.max_input_bytes() - 1);
        assert!(matches!(
            SourceBackedPackage::from_path_with_options(
                &path,
                crate::OpenOptions::new().source_limits(too_small)
            ),
            Err(Error::ResourceLimit(_))
        ));
        assert!(matches!(
            SourceBackedPackage::from_path_with_password_and_options(
                &path,
                "password",
                crate::OpenOptions::new().source_limits(too_small)
            ),
            Err(Error::ResourceLimit(_))
        ));
        let missing = path.with_extension("missing");
        assert!(SourceBackedPackage::from_path_with_password(missing, "password").is_err());
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn owned_reader_limits_apply_before_zip_indexing_and_match_password_path() {
        let limits = input_limits(8);
        assert!(matches!(
            OwnedPackage::from_reader_with_options(
                Cursor::new(vec![0_u8; 8]),
                crate::OpenOptions::new().source_limits(limits)
            ),
            Err(Error::InvalidFormat(_))
        ));
        assert!(matches!(
            OwnedPackage::from_reader_with_options(
                Cursor::new(vec![0_u8; 9]),
                crate::OpenOptions::new().source_limits(limits)
            ),
            Err(Error::ResourceLimit(_))
        ));

        assert!(matches!(
            OwnedPackage::from_reader_with_password_and_options(
                Cursor::new(vec![0_u8; 8]),
                "password",
                crate::OpenOptions::new().source_limits(limits)
            ),
            Err(Error::InvalidFormat(_))
        ));
        assert!(matches!(
            OwnedPackage::from_reader_with_password_and_options(
                Cursor::new(vec![0_u8; 9]),
                "password",
                crate::OpenOptions::new().source_limits(limits)
            ),
            Err(Error::ResourceLimit(_))
        ));
    }

    struct FailingReader;

    impl Read for FailingReader {
        fn read(&mut self, _buffer: &mut [u8]) -> io::Result<usize> {
            Err(io::Error::other("test reader failure"))
        }
    }

    #[test]
    fn owned_password_ingress_handles_validation_read_and_archive_errors() {
        assert!(matches!(
            SourceLimits::builder().max_input_bytes(0),
            Err(crate::Error::InvalidLimit { .. })
        ));

        assert!(matches!(
            OwnedPackage::from_reader_with_password(FailingReader, "password"),
            Err(Error::Io(_))
        ));
        assert!(matches!(
            OwnedPackage::from_bytes_with_password(b"not a ZIP".to_vec(), "password"),
            Err(Error::InvalidFormat(_))
        ));
        assert!(matches!(
            OwnedPackage::from_bytes_with_password_and_options(
                Vec::new(),
                "password",
                crate::OpenOptions::new().source_limits(input_limits(1))
            ),
            Err(Error::InvalidFormat(_))
        ));
    }

    #[test]
    fn unbounded_or_oversized_policies_cannot_be_constructed() {
        assert!(matches!(
            SourceLimits::builder().max_members(usize::MAX),
            Err(crate::Error::InvalidLimit { .. })
        ));
        assert!(matches!(
            SourceLimits::builder().max_input_bytes(SourceLimits::MAXIMUM.max_input_bytes() + 1),
            Err(crate::Error::InvalidLimit { .. })
        ));
    }

    fn input_limits(maximum: u64) -> SourceLimits {
        SourceLimits::builder()
            .max_input_bytes(maximum)
            .unwrap()
            .build()
            .unwrap()
    }

    #[test]
    fn source_backed_rejects_oversized_mimetype_before_payload_read() {
        use std::io::Write;

        let mut zip_buffer = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut zip_buffer));
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            zip.start_file("mimetype", options).unwrap();
            zip.write_all(&vec![b'x'; 4 * 1024 + 1]).unwrap();
            zip.start_file("META-INF/manifest.xml", options).unwrap();
            zip.write_all(
                br#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/></m:manifest>"#,
            )
            .unwrap();
            zip.start_file("Pictures/pad.bin", options).unwrap();
            zip.write_all(&vec![0_u8; 128 * 1024]).unwrap();
            zip.finish().unwrap();
        }
        let archive = soapberry_zip::ZipArchive::from_slice(&zip_buffer).unwrap();
        let mimetype_range = archive
            .entries()
            .filter_map(|entry| {
                let entry = entry.ok()?;
                (entry.file_path().as_ref() == b"mimetype").then(|| {
                    archive
                        .get_entry(entry.wayfinder())
                        .unwrap()
                        .compressed_data_range()
                })
            })
            .next()
            .unwrap();

        let source = CountingSource::new(zip_buffer);
        source.forbid_range(mimetype_range);
        let error = SourceBackedPackage::from_read_at(source.clone()).unwrap_err();
        assert!(matches!(error, Error::ResourceLimit(_)));
        assert_eq!(source.forbidden_read_count(), 0);
    }

    #[test]
    fn source_backed_open_tolerates_and_records_a_relocated_mimetype() {
        use std::io::Write;

        let mut zip_buffer = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut zip_buffer));
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            zip.start_file("META-INF/manifest.xml", options).unwrap();
            zip.write_all(
                br#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/></m:manifest>"#,
            )
            .unwrap();
            zip.start_file("mimetype", options).unwrap();
            zip.write_all(b"application/vnd.oasis.opendocument.text")
                .unwrap();
            zip.finish().unwrap();
        }

        // A re-zipped package whose `mimetype` member is
        // not the first entry opens the way LibreOffice opens it, and the
        // relocation is recorded rather than swallowed.
        let source = CountingSource::new(zip_buffer);
        let package = SourceBackedPackage::from_read_at(source).unwrap();
        assert_eq!(
            package.mimetype().unwrap(),
            "application/vnd.oasis.opendocument.text"
        );
        let defects = package
            .tolerance_report()
            .defects()
            .iter()
            .map(|tolerated| (tolerated.defect, tolerated.context))
            .collect::<Vec<_>>();
        assert_eq!(
            defects,
            [(
                crate::leniency::Defect::Package(crate::leniency::PackageDefect::MimetypeNotFirst),
                0
            )]
        );
        // Materialization keeps the same acceptance and the same single record.
        let owned = package.materialize().unwrap();
        assert_eq!(owned.tolerance_report(), package.tolerance_report());
    }

    #[test]
    fn source_backed_manifest_fallback_requires_canonical_absence() {
        let legacy = valid_manifest_xml(None);

        let source = CountingSource::new(create_manifest_location_package(
            Some(b"<not-a-manifest>"),
            Some(&legacy),
        ));
        assert!(matches!(
            SourceBackedPackage::from_read_at(source),
            Err(Error::InvalidFormat(_))
        ));

        let canonical = valid_manifest_xml(Some("CANONICAL_MARKER"));
        let mut corrupted = create_manifest_location_package(Some(&canonical), Some(&legacy));
        let marker_offset = corrupted
            .windows(b"CANONICAL_MARKER".len())
            .position(|window| window == b"CANONICAL_MARKER")
            .unwrap();
        corrupted[marker_offset] ^= 1;
        let source = CountingSource::new(corrupted);
        let error = SourceBackedPackage::from_read_at(source).unwrap_err();
        assert!(matches!(error, Error::Io(_) | Error::InvalidFormat(_)));

        let oversized = vec![b'x'; SourceLimits::default().max_manifest_bytes() as usize + 1];
        let source = CountingSource::new(create_manifest_location_package(
            Some(&oversized),
            Some(&legacy),
        ));
        assert!(matches!(
            SourceBackedPackage::from_read_at(source),
            Err(Error::ResourceLimit(_))
        ));
    }

    #[test]
    fn source_backed_manifest_fallback_accepts_legacy_only_location() {
        let legacy = valid_manifest_xml(None);
        let source = CountingSource::new(create_manifest_location_package(None, Some(&legacy)));
        let package = SourceBackedPackage::from_read_at(source).unwrap();
        assert_eq!(
            package.mimetype().unwrap(),
            "application/vnd.oasis.opendocument.text"
        );
        assert_eq!(
            package.manifest().unwrap().mimetype,
            package.mimetype().unwrap()
        );
    }

    #[test]
    fn source_backed_maps_each_zip_limit_to_structured_resource_limit() {
        for resource in [
            soapberry_zip::LimitResource::FileCount,
            soapberry_zip::LimitResource::MemberNameBytes,
            soapberry_zip::LimitResource::MetadataBytes,
            soapberry_zip::LimitResource::CompressedSize,
            soapberry_zip::LimitResource::EntrySize,
            soapberry_zip::LimitResource::TotalSize,
        ] {
            let error = map_zip_error(soapberry_zip::Error::from(ZipErrorKind::LimitExceeded {
                resource,
                actual: 7,
                maximum: 6,
            }));
            assert!(matches!(
                error,
                Error::ResourceLimit(ResourceLimit {
                    observed: 7,
                    limit: 6,
                    ..
                })
            ));
        }
    }

    #[test]
    fn source_backed_preserves_ordinary_zip_io_errors() {
        let error = map_zip_error(soapberry_zip::Error::from(io::Error::new(
            io::ErrorKind::UnexpectedEof,
            "positional read failed",
        )));
        assert!(matches!(
            error,
            Error::Io(error) if error.kind() == io::ErrorKind::UnexpectedEof
        ));
    }

    #[test]
    fn source_backed_normalizes_safe_leading_slash_for_archive_and_manifest() {
        assert_eq!(
            normalize_member_path("/content.xml").unwrap(),
            "content.xml"
        );
        assert!(normalize_member_path("/../content.xml").is_err());
        assert!(normalize_member_path("content\\.xml").is_err());
    }

    #[test]
    fn manifest_aliases_cannot_bypass_encryption_metadata() {
        use std::io::Write;

        for alias in [
            "/content.xml",
            "./content.xml",
            "foo/../content.xml",
            "content%2Exml",
            "C:content.xml",
            "foo:content.xml",
        ] {
            let manifest = format!(
                r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/><m:file-entry m:full-path="{alias}" m:media-type="text/xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:start-key-generation m:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" m:key-size="32"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#
            );
            let mut bytes = Vec::new();
            {
                let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
                let options = zip::write::SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Stored);
                zip.start_file("mimetype", options).unwrap();
                zip.write_all(b"application/vnd.oasis.opendocument.text")
                    .unwrap();
                zip.start_file("META-INF/manifest.xml", options).unwrap();
                zip.write_all(manifest.as_bytes()).unwrap();
                zip.start_file("content.xml", options).unwrap();
                zip.write_all(&[0_u8; 32]).unwrap();
                zip.finish().unwrap();
            }

            assert!(SourceBackedPackage::from_read_at(CountingSource::new(bytes.clone())).is_err());
            assert!(
                SourceBackedPackage::from_read_at_with_password(
                    CountingSource::new(bytes.clone()),
                    "wrong",
                )
                .is_err()
            );
            let package = OwnedPackage::from_bytes(bytes.clone()).unwrap();
            assert!(package.package().is_err());
            let package = OwnedPackage::from_bytes_with_password(bytes, "wrong").unwrap();
            assert!(package.package().is_err());
        }
    }

    #[test]
    fn test_owned_package_from_bytes() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data);
        assert!(package.is_ok());
    }

    #[test]
    fn test_owned_package_from_reader() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let cursor = Cursor::new(data);
        let package = OwnedPackage::from_reader(cursor);
        assert!(package.is_ok());
    }

    #[test]
    fn test_owned_package_invalid_data() {
        let invalid_data = b"not a zip file".to_vec();
        let result = OwnedPackage::from_bytes(invalid_data);
        assert!(result.is_err());
    }

    #[test]
    fn test_owned_package_into_inner() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data.clone()).unwrap();
        let inner = package.into_inner();
        assert!(!inner.is_empty());
    }

    #[test]
    fn test_owned_package_as_bytes() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data.clone()).unwrap();
        let bytes = package.as_bytes();
        assert!(!bytes.is_empty());
    }

    #[test]
    fn test_owned_package_mimetype() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data).unwrap();
        assert_eq!(
            package.mimetype().unwrap(),
            "application/vnd.oasis.opendocument.text"
        );
    }

    #[test]
    fn test_owned_package_mimetype_ods() {
        let data = create_test_ods_package();
        let package = OwnedPackage::from_bytes(data).unwrap();
        assert_eq!(
            package.mimetype().unwrap(),
            "application/vnd.oasis.opendocument.spreadsheet"
        );
    }

    #[test]
    fn test_owned_package_mimetype_odp() {
        let data = create_test_odp_package();
        let package = OwnedPackage::from_bytes(data).unwrap();
        assert_eq!(
            package.mimetype().unwrap(),
            "application/vnd.oasis.opendocument.presentation"
        );
    }

    #[test]
    fn test_owned_package_get_file() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data).unwrap();

        let content = package.get_file("content.xml");
        assert!(content.is_ok());
        assert_eq!(content.unwrap(), b"<office:document-content/>");
    }

    #[test]
    fn test_owned_package_get_file_not_found() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data).unwrap();

        let result = package.get_file("nonexistent.xml");
        assert!(result.is_err());
    }

    #[test]
    fn test_owned_package_has_file() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data).unwrap();

        assert!(package.has_file("content.xml").unwrap());
        assert!(package.has_file("styles.xml").unwrap());
        assert!(!package.has_file("nonexistent.xml").unwrap());
    }

    #[test]
    fn test_owned_package_files() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data).unwrap();

        let files = package.files().unwrap();
        assert!(files.contains(&"mimetype".to_string()));
        assert!(files.contains(&"content.xml".to_string()));
        assert!(files.contains(&"styles.xml".to_string()));
        assert!(files.contains(&"META-INF/manifest.xml".to_string()));
        assert!(files.contains(&"Pictures/image.png".to_string()));
    }

    #[test]
    fn test_owned_package_media_files() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = OwnedPackage::from_bytes(data).unwrap();

        let media_files = package.media_files().unwrap();
        assert!(media_files.contains(&"Pictures/image.png".to_string()));
    }

    #[test]
    fn test_package_new() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data);
        assert!(package.is_ok());
    }

    #[test]
    fn test_package_new_invalid_data() {
        let invalid_data = b"not a zip file";
        let result = Package::new(invalid_data);
        assert!(result.is_err());
    }

    #[test]
    fn test_package_mimetype() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();
        assert_eq!(
            package.mimetype(),
            "application/vnd.oasis.opendocument.text"
        );
    }

    #[test]
    fn test_package_get_file() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();

        let content = package.get_file("content.xml").unwrap();
        assert_eq!(content, b"<office:document-content/>");
    }

    #[test]
    fn test_package_get_file_not_found() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();

        let result = package.get_file("nonexistent.xml");
        assert!(result.is_err());
    }

    #[test]
    fn test_package_has_file() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();

        assert!(package.has_file("content.xml"));
        assert!(!package.has_file("nonexistent.xml"));
    }

    #[test]
    fn test_package_files() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();

        let files = package.files().unwrap();
        assert!(!files.is_empty());
        assert!(files.contains(&"content.xml".to_string()));
    }

    #[test]
    fn test_package_media_files() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();

        let media_files = package.media_files().unwrap();
        assert!(media_files.contains(&"Pictures/image.png".to_string()));
    }

    #[test]
    fn test_package_has_media() -> Result<()> {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data)?;

        assert!(package.has_media()?);
        Ok(())
    }

    #[test]
    fn test_package_manifest() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let package = Package::new(&data).unwrap();

        let manifest = package.manifest();
        assert_eq!(manifest.mimetype, "application/vnd.oasis.opendocument.text");
    }

    #[test]
    fn test_owned_package_package_method() {
        let data = create_test_odf_package("application/vnd.oasis.opendocument.text");
        let owned = OwnedPackage::from_bytes(data).unwrap();

        let package = owned.package();
        assert!(package.is_ok());
        assert_eq!(
            package.unwrap().mimetype(),
            "application/vnd.oasis.opendocument.text"
        );
    }

    #[test]
    fn test_package_media_files_various_formats() {
        use std::io::Write;

        let mut zip_buffer = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut zip_buffer));
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);

            // Write mimetype file
            zip.start_file("mimetype", options).unwrap();
            zip.write_all(b"application/vnd.oasis.opendocument.text")
                .unwrap();

            // Write manifest.xml
            let manifest_xml = r#"<?xml version="1.0"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
    <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
</manifest:manifest>"#;
            zip.start_file("META-INF/manifest.xml", options).unwrap();
            zip.write_all(manifest_xml.as_bytes()).unwrap();

            // Write various media files
            zip.start_file("Pictures/photo.jpg", options).unwrap();
            zip.write_all(b"fake jpg data").unwrap();

            zip.start_file("Pictures/chart.jpeg", options).unwrap();
            zip.write_all(b"fake jpeg data").unwrap();

            zip.start_file("media/animation.gif", options).unwrap();
            zip.write_all(b"fake gif data").unwrap();

            zip.start_file("Object/image.svg", options).unwrap();
            zip.write_all(b"<svg/>").unwrap();

            zip.start_file("media/diagram.png", options).unwrap();
            zip.write_all(b"fake png data").unwrap();

            zip.finish().unwrap();
        }

        let package = Package::new(&zip_buffer).unwrap();
        let media_files = package.media_files().unwrap();

        assert!(media_files.contains(&"Pictures/photo.jpg".to_string()));
        assert!(media_files.contains(&"Pictures/chart.jpeg".to_string()));
        assert!(media_files.contains(&"media/animation.gif".to_string()));
        assert!(media_files.contains(&"Object/image.svg".to_string()));
        assert!(media_files.contains(&"media/diagram.png".to_string()));
    }

    /// A conforming package opens through every owner with a present but
    /// empty tolerance report: nothing was tolerated, and nothing was
    /// recorded.
    #[test]
    fn conformant_fixture_opens_with_an_empty_tolerance_report() {
        let data = include_bytes!("../../../../test-data/odf/odt/shape-text-in-paragraph.odt");

        // Owned open: the carrier exists and is empty.
        let owned = OwnedPackage::from_bytes(data.to_vec()).unwrap();
        assert!(owned.tolerance_report().is_clean());
        assert_eq!(owned.tolerance_report().total(), 0);
        assert!(owned.clone_without_password().tolerance_report().is_clean());

        // Positional open: the same carrier contract.
        let source = CountingSource::new(data.to_vec());
        let positional = SourceBackedPackage::from_read_at(source).unwrap();
        assert!(positional.tolerance_report().is_clean());

        // Materialization carries the opening report across owners.
        let materialized = positional.materialize().unwrap();
        assert!(materialized.tolerance_report().is_clean());

        // Smart detection retains the report on the prepared handoff.
        let prepared = crate::detect::prepared_or_original(data.to_vec(), SourceLimits::default())
            .unwrap_or_else(|_| panic!("conforming fixture must be detected"));
        assert_eq!(prepared.format(), crate::detect::Format::Odt);
        assert!(prepared.tolerance_report().is_clean());
    }
}
