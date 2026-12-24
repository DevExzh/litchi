//! Opened-package metadata transactions.
//!
//! [`Package::edit_metadata`] stages edits of the document properties held
//! in `\x05SummaryInformation`, `\x05DocumentSummaryInformation` and its
//! user-defined section, [`Edit::commit`] publishes a new [`Package`], and
//! [`Package::apply_metadata`] replays a [`Patch`] onto the exact source it
//! was made from. The source package is never mutated; dropping an [`Edit`]
//! discards it.
//!
//! [`Edit::remove_print_metadata`] and [`Edit::set_print_driver`] edit the
//! main FIB and the active table stream in the same transaction.
//!
//! The edit defers reading the three sections until the first property
//! operation or commit, then stages back only the sections that changed,
//! through the DOC property-set transaction
//! ([`super::property_set`]), so an exact no-op commits the source package
//! unchanged and a changed commit keeps every other stream and the root
//! class identifier. A missing stream is created with the Windows-1252 code
//! page. Encrypted documents are refused: their properties would have to be
//! written as plaintext next to the protected content.
//!
//! ```
//! let mut builder = litchi_doc::Builder::new();
//! builder.add_paragraph("Body")?;
//! let package = builder.build()?;
//!
//! let mut edit = package.edit_metadata()?;
//! edit.merge_metadata(&litchi_core::Metadata {
//!     title: Some("Quarterly report".to_owned()),
//!     ..litchi_core::Metadata::default()
//! })?;
//! let commit = edit.commit()?;
//! assert!(commit.diagnostics().changed());
//! let (edited, patch) = commit.into_parts();
//! assert_eq!(edited.metadata()?.title.as_deref(), Some("Quarterly report"));
//!
//! // The patch replays onto its source and reverts through its inverse.
//! let replayed = package.apply_metadata(&patch)?.into_package();
//! assert_eq!(replayed.to_bytes()?, edited.to_bytes()?);
//! let reverted = edited.apply_metadata(&patch.inverse())?.into_package();
//! assert_eq!(reverted.to_bytes()?, package.to_bytes()?);
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

use std::fmt;
use std::io::Cursor;
use std::sync::Arc;

use litchi_cfb::{OleError, OleFile};
use litchi_ole_common::property_set::SummaryProperties;
use litchi_ole_common::property_set::summary_properties::MetadataError;

use super::property_set;
use super::{Error as PackageError, OpenOptions, Package};
use crate::parts::fib::FileInformationBlock;
use crate::parts::print_environment::{
    FIB_INDEX_PR_DRVR, FIB_INDEX_PR_ENV_LAND, MAX_PRINT_METADATA_BYTES, PrintDriver,
};

/// A metadata transaction limit dimension.
///
/// The property sets bound their own text (1 MiB per value) and the
/// republished package is admitted under the source package's
/// [`super::SourceLimits`], so no caller-selected dimension exists yet.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {}

/// A metadata transaction failure.
///
/// Messages name structural facts only (the unified field, the stream);
/// authored property values are never included.
#[derive(Debug)]
#[non_exhaustive]
pub enum Error {
    /// The source package could not be read, or the edited bytes could not
    /// be republished as a DOC package.
    Package(PackageError),
    /// A unified metadata field cannot be stored, or its value was refused.
    Metadata(MetadataError),
    /// A property-set edit was refused (an invalid value or name, or a source
    /// stream that cannot be rewritten without loss).
    Property(OleError),
    /// A shared property-set or object refusal with its typed classification.
    Object(litchi_ole_common::Error),
    /// The document is encrypted; its properties cannot be rewritten without
    /// storing them in plaintext.
    Encrypted,
    /// The patch was made from a different source package.
    PatchConflict,
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Package(error) => write!(formatter, "DOC package error: {error}"),
            Self::Metadata(error) => fmt::Display::fmt(error, formatter),
            Self::Property(_) => formatter.write_str("DOC document property edit was refused"),
            Self::Object(error) => write!(formatter, "DOC property-set error: {error}"),
            Self::Encrypted => {
                formatter.write_str("the metadata of an encrypted DOC document cannot be rewritten")
            },
            Self::PatchConflict => {
                formatter.write_str("the DOC metadata patch was made from a different package")
            },
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Package(error) => Some(error),
            Self::Metadata(error) => Some(error),
            Self::Property(error) => Some(error),
            Self::Object(error) => Some(error),
            Self::Encrypted | Self::PatchConflict => None,
        }
    }
}

impl From<PackageError> for Error {
    fn from(error: PackageError) -> Self {
        Self::Package(error)
    }
}

impl From<MetadataError> for Error {
    fn from(error: MetadataError) -> Self {
        Self::Metadata(error)
    }
}

impl From<OleError> for Error {
    fn from(error: OleError) -> Self {
        Self::Property(error)
    }
}

impl From<litchi_ole_common::Error> for Error {
    fn from(error: litchi_ole_common::Error) -> Self {
        Self::Object(error)
    }
}

/// A metadata transaction result.
pub type Result<T> = std::result::Result<T, Error>;

/// Content-free diagnostics of one metadata commit.
pub use litchi_core::edit::Diagnostics;

/// An exact-source, reversible metadata patch.
#[derive(Clone, PartialEq, Eq)]
pub struct Patch {
    before: Arc<[u8]>,
    after: Arc<[u8]>,
}

impl fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("before_bytes", &self.before.len())
            .field("after_bytes", &self.after.len())
            .finish()
    }
}

impl Patch {
    /// Combine a preceding document edit with this metadata edit into
    /// one exact-source patch, sharing the two outer snapshots.
    ///
    /// # Errors
    ///
    /// Returns [`Error::PatchConflict`] if the snapshots do not meet.
    pub fn after_document_edit(mut self, previous: &super::Patch) -> Result<Self> {
        if self.before_bytes() != previous.after_bytes() {
            return Err(Error::PatchConflict);
        }
        self.before = previous.inner.before().bytes_shared();
        Ok(self)
    }

    /// Whether applying the patch changes nothing.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        self.before == self.after
    }

    /// The patch that undoes this one, applicable to its result.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            before: Arc::clone(&self.after),
            after: Arc::clone(&self.before),
        }
    }

    /// The exact package bytes the patch applies to.
    #[must_use]
    pub fn before_bytes(&self) -> &[u8] {
        &self.before
    }

    /// The exact package bytes the patch produces.
    #[must_use]
    pub fn after_bytes(&self) -> &[u8] {
        &self.after
    }
}

/// A published metadata edit: the new package, its exact reversible patch
/// and diagnostics.
pub type Commit = litchi_core::edit::Commit<Package, Patch>;

/// A staged metadata transaction over one immutable [`Package`].
pub struct Edit {
    base: Package,
    options: super::EditOptions,
    before: Option<Arc<[u8]>>,
    transaction: Option<property_set::Staging>,
    initial: Option<SummaryProperties>,
    properties: Option<SummaryProperties>,
    clear_print: bool,
    driver: Option<Box<PrintDriver>>,
}

impl fmt::Debug for Edit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Edit")
            .field(
                "changed",
                &(self.clear_print || self.driver.is_some() || self.initial != self.properties),
            )
            .finish_non_exhaustive()
    }
}

impl Edit {
    fn new(base: &Package, options: super::EditOptions) -> Result<Self> {
        Ok(Self {
            base: base.clone(),
            options,
            before: None,
            transaction: None,
            properties: None,
            initial: None,
            clear_print: false,
            driver: None,
        })
    }

    fn unencrypted_source(&self) -> Result<Vec<u8>> {
        let bytes = self.base.to_bytes()?;
        if is_encrypted(&bytes)? {
            return Err(Error::Encrypted);
        }
        Ok(bytes)
    }

    fn ensure_loaded(&mut self) -> Result<()> {
        if self.transaction.is_some() {
            return Ok(());
        }
        let source = property_set::Snapshot::from_bytes(self.unencrypted_source()?)?;
        let before = source.bytes_shared();
        let transaction =
            property_set::Staging::new(source, self.options.protection_policy_value())?;
        let initial = SummaryProperties::from_editor(transaction.editor())?;
        self.before = Some(before);
        self.properties = Some(initial.clone());
        self.initial = Some(initial);
        self.transaction = Some(transaction);
        Ok(())
    }

    /// The staged document properties.
    pub fn properties(&mut self) -> Result<&SummaryProperties> {
        self.ensure_loaded()?;
        self.properties.as_ref().ok_or_else(|| {
            Error::Package(PackageError::InvalidFormat(
                "metadata properties were not initialized".into(),
            ))
        })
    }

    /// Check that the source allows changed metadata. Use before combining
    /// independent assignments whose changes could cancel before commit.
    ///
    /// # Errors
    ///
    /// Returns a source error or a protection refusal. Exact no-ops can
    /// still be committed individually under the normal policy.
    pub fn check_change_access(&mut self) -> Result<()> {
        self.ensure_loaded()?;
        if let Some(transaction) = &self.transaction {
            transaction.check_change_access()?;
        }
        Ok(())
    }

    /// Mutable access to the staged properties: set or remove one property
    /// by name ([`SummaryProperties::set`], [`SummaryProperties::remove`]),
    /// custom properties, and typed section edits.
    pub fn properties_mut(&mut self) -> Result<&mut SummaryProperties> {
        self.ensure_loaded()?;
        self.properties.as_mut().ok_or_else(|| {
            Error::Package(PackageError::InvalidFormat(
                "metadata properties were not initialized".into(),
            ))
        })
    }

    /// Set every field `metadata` carries, keeping the others.
    ///
    /// Returns whether a staged property changed.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Metadata`], leaving the staged properties unchanged,
    /// for a field the property sets cannot store or a refused value.
    pub fn merge_metadata(&mut self, metadata: &litchi_core::Metadata) -> Result<bool> {
        Ok(self.properties_mut()?.merge_metadata(metadata)?)
    }

    /// Erase the printer records referenced by the main FIB and clear their pointers.
    ///
    /// This also discards a staged driver. If all three lengths are zero,
    /// removal alone preserves the exact source bytes, including unused offsets.
    ///
    /// Fast-saved documents can retain older copies in unreferenced data and
    /// in the inactive table stream. The patch and its inverse retain the
    /// original bytes, including the erased printer records.
    ///
    /// # Errors
    ///
    /// Returns an error if the source cannot be opened for metadata editing.
    /// Commit refuses ranges that cannot be erased safely.
    pub fn remove_print_metadata(&mut self) -> Result<()> {
        // The property-set editor refuses signed sources even for a no-op.
        // Only open it when a printer record actually needs erasing.
        let doc = self.base.document();
        if !(FIB_INDEX_PR_DRVR..=FIB_INDEX_PR_ENV_LAND)
            .all(|index| matches!(doc.fib().get_table_pointer(index), Some((_, 0))))
        {
            self.ensure_loaded()?;
        }
        self.clear_print = true;
        self.driver = None;
        Ok(())
    }

    /// Set the four NUL-terminated ANSI strings of `PrDrvr` ([MS-DOC] 2.9.211).
    ///
    /// Build the record with [`PrintDriver::new`]. Setting it preserves the
    /// portrait and landscape environments (`PrEnvPort` and `PrEnvLand`),
    /// which can contain the previous printer name. To discard them, call
    /// [`Self::remove_print_metadata`] before setting the new driver.
    ///
    /// Fast-saved documents can retain older copies outside the active ranges
    /// and in the inactive table stream. The patch and its inverse retain the
    /// original bytes.
    ///
    /// # Errors
    ///
    /// Refuses trailing data after the four names or a source that cannot be edited.
    pub fn set_print_driver(&mut self, driver: PrintDriver) -> Result<()> {
        if !driver.trailing().is_empty() {
            return Err(PackageError::InvalidFormat("PrDrvr has trailing data".into()).into());
        }
        self.ensure_loaded()?;
        self.driver = Some(Box::new(driver));
        Ok(())
    }

    /// Publish the staged properties as a new package.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Property`] when a changed source stream cannot be
    /// rewritten without loss, and [`Error::Package`] when the edited bytes
    /// cannot be republished (for example under the protection policy).
    pub fn commit(mut self) -> Result<Commit> {
        if self.clear_print && self.transaction.is_none() {
            let before = self.unencrypted_source()?;
            return Ok(unchanged(self.base, Arc::from(before)));
        }
        self.ensure_loaded()?;
        let Self {
            base,
            before: Some(before),
            options,
            transaction: Some(mut transaction),
            initial: Some(initial),
            properties: Some(properties),
            clear_print,
            driver,
        } = self
        else {
            return Err(Error::Package(PackageError::InvalidFormat(
                "metadata edit was not initialized".into(),
            )));
        };
        if properties != initial {
            properties.stage_changes(&initial, transaction.editor_mut())?;
        } else if !clear_print && driver.is_none() {
            return Ok(unchanged(base, before));
        }
        let mut bytes = transaction.finish()?;
        if clear_print || driver.is_some() {
            bytes = rewrite_print(
                bytes,
                base.document().fib(),
                &options,
                clear_print,
                driver.as_deref(),
            )?;
        }
        let after: Arc<[u8]> = Arc::from(bytes);
        if before == after {
            return Ok(unchanged(base, before));
        }
        let package = reopen(&base, &after)?.with_edit_options(&options);
        Ok(Commit::new(
            package,
            Patch { before, after },
            Diagnostics::CHANGED,
        ))
    }
}

impl Package {
    /// Start a metadata transaction over this package.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Encrypted`] for an encrypted document, and an error
    /// when the property streams cannot be read or are invalid.
    pub fn edit_metadata(&self) -> Result<Edit> {
        self.refuse_read_only()?;
        Edit::new(self, self.retained_edit_options())
    }

    /// Start a metadata edit of this package under explicit edit options
    /// (their protection policy authorizes a changed write).
    ///
    /// # Errors
    ///
    /// As [`Package::edit_metadata`].
    pub fn edit_metadata_with_options(&self, options: super::EditOptions) -> Result<Edit> {
        self.refuse_read_only()?;
        Edit::new(self, self.constrained_edit_options(options))
    }

    /// Apply a metadata patch to the exact package it was made from.
    ///
    /// # Errors
    ///
    /// Returns [`Error::PatchConflict`] when this package is not the patch's
    /// source, and [`Error::Package`] when its result cannot be republished.
    pub fn apply_metadata(&self, patch: &Patch) -> Result<Commit> {
        let bytes = self.to_bytes()?;
        if bytes.as_slice() != patch.before_bytes() {
            return Err(Error::PatchConflict);
        }
        if patch.is_noop() {
            return Ok(Commit::new(
                self.clone(),
                patch.clone(),
                Diagnostics::UNCHANGED,
            ));
        }
        let protection = property_set::classify_host(&bytes)?;
        self.retained_edit_options()
            .protection_policy_value()
            .authorize(protection)?;
        let package =
            reopen(self, patch.after_bytes())?.with_edit_options(&self.retained_edit_options());
        Ok(Commit::new(package, patch.clone(), Diagnostics::CHANGED))
    }
}

fn unchanged(base: Package, bytes: Arc<[u8]>) -> Commit {
    Commit::new(
        base,
        Patch {
            before: Arc::clone(&bytes),
            after: bytes,
        },
        Diagnostics::UNCHANGED,
    )
}

fn reopen(base: &Package, bytes: &[u8]) -> Result<Package> {
    Ok(Package::from_bytes_with_options(
        bytes,
        OpenOptions::default()
            .source_limits(base.source_limits())
            .leniency(base.leniency()),
    )?)
}

/// Whether the FIB declares the document encrypted (XOR or RC4).
fn is_encrypted(bytes: &[u8]) -> Result<bool> {
    let mut ole = OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())?;
    let word = ole.open_stream(&["WordDocument"])?;
    let fib = FileInformationBlock::parse(&word)?;
    Ok(fib.is_encrypted())
}

/// Append changed driver data and erase superseded bytes in the active ranges.
fn rewrite_print(
    bytes: Vec<u8>,
    fib: &FileInformationBlock,
    options: &super::EditOptions,
    clear: bool,
    mut driver: Option<&PrintDriver>,
) -> Result<Vec<u8>> {
    use crate::parts::fib::WORD_97_NFIB;
    use litchi_ole_common::object::{self, Targets};

    let settings = object::OpenOptions::new()
        .targets(Targets::new([])?)
        .limits(options.revision_limits_value());
    let mut edit = object::Package::open_with_options(bytes, settings)?.edit()?;
    let word_path = ["WordDocument".to_owned()];
    let mut word = fib.raw_data().to_vec();
    let count = fib.table_pointer_count().unwrap_or_default();
    if fib.version() < WORD_97_NFIB || count <= FIB_INDEX_PR_ENV_LAND || fib.next_fib_page() != 0 {
        return Err(PackageError::InvalidFormat(
            "print edits require a single complete Word 97 or later FIB".into(),
        )
        .into());
    }
    let table_path = [if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    }
    .to_owned()];
    let mut table = edit
        .stream(&table_path)
        .ok_or_else(|| PackageError::StreamNotFound(table_path[0].clone()))?
        .to_vec();
    let protection = crate::parts::protection::classify(fib, &table)?;
    // FibRgFcLcb97 starts at byte 154 and each fc/lcb pair occupies eight bytes.
    const FIRST: usize = 154 + FIB_INDEX_PR_DRVR * 8;
    let last = if clear {
        FIB_INDEX_PR_ENV_LAND
    } else {
        FIB_INDEX_PR_DRVR
    };
    let mut changed = false;
    for index in FIB_INDEX_PR_DRVR..=last {
        let (fc, lcb) = fib
            .get_table_pointer(index)
            .ok_or_else(|| PackageError::Corrupted("missing print pointer".into()))?;
        if lcb != 0 {
            let end = fc
                .checked_add(lcb)
                .filter(|&end| {
                    end as usize <= table.len() && lcb as usize <= MAX_PRINT_METADATA_BYTES
                })
                .ok_or_else(|| PackageError::Corrupted("invalid print metadata range".into()))?;
            let data = &mut table[fc as usize..end as usize];
            if index == FIB_INDEX_PR_DRVR && driver.is_some_and(|value| value.bytes() == data) {
                driver = None;
                continue;
            }
            for other in 0..count {
                if other != index
                    && let Some((offset, length)) = fib.get_table_pointer(other)
                    && length != 0
                    && offset < end
                    && offset.saturating_add(length) > fc
                {
                    return Err(PackageError::Corrupted(
                        "print metadata overlaps another FIB range".into(),
                    )
                    .into());
                }
            }
            data.fill(0);
            let pointer = 154 + index * 8;
            word[pointer..pointer + 8].fill(0);
            changed = true;
        }
    }
    if let Some(driver) = driver {
        let data = driver.bytes();
        let fc = u32::try_from(table.len())
            .map_err(|_| PackageError::Corrupted("table stream exceeds u32".into()))?;
        let lcb = u32::try_from(data.len())
            .map_err(|_| PackageError::Corrupted("PrDrvr exceeds u32".into()))?;
        fc.checked_add(lcb)
            .ok_or_else(|| PackageError::Corrupted("PrDrvr range overflows".into()))?;
        table.extend_from_slice(data);
        word[FIRST..FIRST + 4].copy_from_slice(&fc.to_le_bytes());
        word[FIRST + 4..FIRST + 8].copy_from_slice(&lcb.to_le_bytes());
        changed = true;
    }
    if changed {
        options.protection_policy_value().authorize(protection)?;
        edit.put_stream(&word_path, word)?;
        edit.put_stream(&table_path, table)?;
    }
    Ok(super::object_package_bytes(edit.commit()?.package())?)
}
