//! Low-level, read-only API to a serialized Open Packaging Convention (OPC) package.
//!
//! This module provides the `PackageReader` for parsing OPC packages, including
//! content type mapping, relationship resolution, and part loading. It uses
//! efficient algorithms for parsing and minimal memory allocation.

use crate::constants::{content_type as ct, namespace};
use crate::content_type::ContentTypeMap;
use crate::error::{OpcError, Result};
use crate::execution::OpenSession;
use crate::leniency::{
    CDATA_NODE, ContentTypeDefect, RelationshipDefect, TEXT_NODE, ToleranceReport, bounded_name,
};
use crate::limits::{SourceLimitKind, SourceLimits};
use crate::members::{NonPartMember, NonPartReason, PartNameIndex, part_name_for_member};
use crate::packuri::{CONTENT_TYPES_URI, PACKAGE_URI, PackURI};
use crate::payload::{DeferredPartSource, PartPayload};
use crate::phys_pkg::PhysPkgReader;
use crate::rel::{TargetMode, relationship_target_components};
use crate::xml_attributes::BytesStartExt as _;
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use smallvec::SmallVec;
use std::cell::RefCell;
use std::collections::{HashMap, HashSet, TryReserveError};
use std::io::{Read, Seek, SeekFrom};
use std::sync::Arc;

/// Locate and index a positional ZIP archive after admitting its complete
/// central-directory entry count.
///
/// `ArchiveLimits::max_files` intentionally counts non-directory members, so
/// it cannot enforce the OPC `ArchiveTotalEntries` policy by itself. Locate
/// the EOCD first, check its physical entry count, and only then let the
/// indexed reader reserve its per-entry maps and layout vectors. Locating
/// holds at most the locator's bounded central-directory prefill, which the
/// index then reuses as its scan buffer, so no per-entry ownership is
/// allocated before the policy check and no read is repeated.
pub(crate) fn indexed_archive_with_limits<R: soapberry_zip::ReaderAt>(
    reader: R,
    end_offset: u64,
    limits: SourceLimits,
) -> Result<soapberry_zip::office::IndexedArchive<R>> {
    let located = soapberry_zip::office::LocatedArchive::locate(reader, end_offset)
        .map_err(OpcError::from)?;
    limits.check(
        SourceLimitKind::ArchiveTotalEntries,
        located.declared_entries(),
        limits.max_archive_total_entries() as u64,
    )?;
    let archive = located.index(limits.zip_limits()).map_err(OpcError::from)?;
    // Source-backed ingress performs this bounded fixed-header scan before it
    // reserves catalog objects. IndexedArchive retains a proof under its
    // existing byte-stable ReaderAt contract, so the source catalog's own
    // fail-closed guard does not reread every local header.
    archive
        .validate_unencrypted_entries()
        .map_err(OpcError::from)?;
    Ok(archive)
}

/// The small ZIP surface needed by the structural OPC reader.
///
/// Keeping this behind a private trait lets the eager byte-slice ingress and
/// the source-backed ingress share exactly the same conformance checks.
pub(crate) trait ArchiveAccess {
    fn len(&self) -> usize;
    fn file_names(&self) -> Box<dyn Iterator<Item = &str> + '_>;
    fn metadata(
        &self,
        name: &str,
    ) -> std::result::Result<soapberry_zip::office::Metadata, soapberry_zip::Error>;
    fn read(&self, name: &str) -> std::result::Result<Vec<u8>, soapberry_zip::Error>;
    fn read_stored_borrowed<'a>(
        &'a self,
        name: &str,
    ) -> std::result::Result<Option<&'a [u8]>, soapberry_zip::Error>;

    /// Tell the accessor how many relationship members this package carries,
    /// before any structural read has run.
    ///
    /// [`PackageReader::source_catalog`] already counts them for the
    /// `RelationshipParts` limit, so this hands an existing number to the
    /// accessor rather than computing a new one. A positional archive uses it
    /// to decide whether keeping one read session is worth the workspace it
    /// retains; every other implementation ignores it.
    fn note_relationship_member_count(&self, _relationship_members: usize) {}

    /// Reject ZIP encryption in either central or local member headers before
    /// the OPC catalog allocates retained structures or materializes payloads.
    fn validate_unencrypted_entries(&self) -> std::result::Result<(), soapberry_zip::Error>;

    /// Return a shared materialization when this archive has a validated,
    /// reusable decompression path. Positional archives intentionally retain
    /// the default `None` so their structural reads stay caller-owned.
    fn read_shared(
        &self,
        _name: &str,
    ) -> std::result::Result<Option<Arc<Vec<u8>>>, soapberry_zip::Error> {
        Ok(None)
    }
}

/// A structural ZIP member can be consumed directly from a validated stored
/// source, while a deflated member must first be materialized. Keeping this
/// distinction private prevents archive storage details from entering the
/// ordinary OPC model.
enum StructuralMember<'a> {
    Borrowed(&'a [u8]),
    Shared(Arc<Vec<u8>>),
    Owned(Vec<u8>),
}

impl StructuralMember<'_> {
    fn into_shared(self) -> Result<Arc<Vec<u8>>> {
        self.into_shared_with_resource("OPC retained relationship XML")
    }

    fn into_shared_with_resource(self, resource: &'static str) -> Result<Arc<Vec<u8>>> {
        match self {
            Self::Shared(bytes) => Ok(bytes),
            Self::Owned(bytes) => Ok(Arc::new(bytes)),
            Self::Borrowed(bytes) => {
                let mut owned = Vec::new();
                owned
                    .try_reserve_exact(bytes.len())
                    .map_err(|source| allocation(resource, source))?;
                owned.extend_from_slice(bytes);
                Ok(Arc::new(owned))
            },
        }
    }

    fn as_bytes(&self) -> &[u8] {
        match self {
            Self::Borrowed(bytes) => bytes,
            Self::Shared(bytes) => bytes,
            Self::Owned(bytes) => bytes,
        }
    }
}

fn read_structural_member<'a, A: ArchiveAccess + ?Sized>(
    archive: &'a A,
    name: &str,
) -> Result<StructuralMember<'a>> {
    match archive.read_stored_borrowed(name)? {
        Some(bytes) => Ok(StructuralMember::Borrowed(bytes)),
        None => match archive.read_shared(name)? {
            Some(bytes) => Ok(StructuralMember::Shared(bytes)),
            None => archive
                .read(name)
                .map(StructuralMember::Owned)
                .map_err(Into::into),
        },
    }
}

impl ArchiveAccess for soapberry_zip::office::LazyArchiveReader<'_> {
    fn len(&self) -> usize {
        Self::len(self)
    }

    fn file_names(&self) -> Box<dyn Iterator<Item = &str> + '_> {
        Box::new(Self::file_names(self))
    }

    fn metadata(
        &self,
        name: &str,
    ) -> std::result::Result<soapberry_zip::office::Metadata, soapberry_zip::Error> {
        Self::metadata(self, name)
    }

    fn read(&self, name: &str) -> std::result::Result<Vec<u8>, soapberry_zip::Error> {
        Self::read(self, name)
    }

    fn read_stored_borrowed<'a>(
        &'a self,
        name: &str,
    ) -> std::result::Result<Option<&'a [u8]>, soapberry_zip::Error> {
        Self::read_stored_borrowed(self, name)
    }

    fn validate_unencrypted_entries(&self) -> std::result::Result<(), soapberry_zip::Error> {
        Self::validate_unencrypted_entries(self)
    }

    fn read_shared(
        &self,
        name: &str,
    ) -> std::result::Result<Option<Arc<Vec<u8>>>, soapberry_zip::Error> {
        Self::read_shared(self, name).map(Some)
    }
}

impl<R: soapberry_zip::ReaderAt> ArchiveAccess for soapberry_zip::office::IndexedArchive<R> {
    fn len(&self) -> usize {
        Self::len(self)
    }

    fn file_names(&self) -> Box<dyn Iterator<Item = &str> + '_> {
        Box::new(Self::file_names(self))
    }

    fn metadata(
        &self,
        name: &str,
    ) -> std::result::Result<soapberry_zip::office::Metadata, soapberry_zip::Error> {
        Self::metadata(self, name)
    }

    fn read(&self, name: &str) -> std::result::Result<Vec<u8>, soapberry_zip::Error> {
        Self::read(self, name)
    }

    fn read_stored_borrowed<'a>(
        &'a self,
        _name: &str,
    ) -> std::result::Result<Option<&'a [u8]>, soapberry_zip::Error> {
        // Positional sources may be remote, mutable, or backed by a file. A
        // borrowed payload would not have a sound lifetime, so they always
        // use the owned read path.
        Ok(None)
    }

    fn validate_unencrypted_entries(&self) -> std::result::Result<(), soapberry_zip::Error> {
        Self::validate_unencrypted_entries(self)
    }
}

/// Relationship members a package must carry before a structural admission
/// pass keeps one Deflate decoder instead of building one per member.
///
/// **The rule.** Keep the session only when it will avoid at least this many
/// decoder constructions, so that the one workspace it retains is repaid at
/// least sixteenfold in workspace it does not allocate and does not zero.
///
/// **Why a rule is needed.** The trade has a fixed side. Keeping the decoder
/// raises the open's heap high-water by one workspace — 80,320 bytes, zlib-rs
/// inflate state plus flate2's 32 KiB `BufReader` — for the length of the pass,
/// where the old code handed those pages back between members. That is
/// immaterial when the open allocates megabytes and material when it does not.
/// Measured on one host: a 445-member PPTX opened in a fresh process is 2.20%
/// faster at p50 and takes one extra minor page fault, while a 20-member DOCX
/// carrying three relationship members is 1.08% slower and takes eight.
/// Relationship members are counted rather than archive members because they
/// are exactly the members the session would serve: the pass reads
/// `[Content_Types].xml` once and then one `.rels` per relationship-bearing
/// part.
///
/// The value is a scoped measurement, not a constant of nature; it is stated
/// here so that a different allocator, platform or corpus can re-derive it.
pub(crate) const SESSION_MEMBER_THRESHOLD: usize = 16;

/// One indexed archive plus the sequential read session that its structural
/// admission reads share.
///
/// Structural admission reads `[Content_Types].xml` and one `.rels` member per
/// visited part, one after another, on a single thread. Giving that pass one
/// [`IndexedReadSession`](soapberry_zip::office::IndexedReadSession) lets the
/// pass reset a single Deflate decoder between members instead of building one
/// per member. Nothing else about a read changes: name admission, the local
/// header, CRC, declared-size and data-descriptor checks, the limits and every
/// error identity are the archive's own, because the session performs exactly
/// the read the one-shot entry point performs — and a package below
/// [`SESSION_MEMBER_THRESHOLD`] keeps no session at all, so it takes the
/// one-shot path it always took.
///
/// The wrapper is an operation-scoped stack value. It is never stored in a
/// package, so the retained decoder workspace lives only for the length of the
/// admission pass, and its `RefCell` never crosses a thread.
pub(crate) struct SessionedArchive<'archive, R: soapberry_zip::ReaderAt> {
    archive: &'archive soapberry_zip::office::IndexedArchive<R>,
    session: RefCell<Option<soapberry_zip::office::IndexedReadSession<'archive, R>>>,
}

impl<'archive, R: soapberry_zip::ReaderAt> SessionedArchive<'archive, R> {
    /// Borrow one indexed archive for a single structural admission pass.
    ///
    /// No session exists yet. The pass installs one through
    /// [`ArchiveAccess::note_relationship_member_count`] if, and only if, the
    /// count it already computed reaches [`SESSION_MEMBER_THRESHOLD`], so a
    /// package below the threshold neither keeps a workspace nor pays anything
    /// to find that out.
    pub(crate) fn new(archive: &'archive soapberry_zip::office::IndexedArchive<R>) -> Self {
        Self {
            archive,
            session: RefCell::new(None),
        }
    }
}

impl<R: soapberry_zip::ReaderAt> ArchiveAccess for SessionedArchive<'_, R> {
    fn len(&self) -> usize {
        self.archive.len()
    }

    fn file_names(&self) -> Box<dyn Iterator<Item = &str> + '_> {
        Box::new(self.archive.file_names())
    }

    fn metadata(
        &self,
        name: &str,
    ) -> std::result::Result<soapberry_zip::office::Metadata, soapberry_zip::Error> {
        self.archive.metadata(name)
    }

    fn validate_unencrypted_entries(&self) -> std::result::Result<(), soapberry_zip::Error> {
        self.archive.validate_unencrypted_entries()
    }

    fn note_relationship_member_count(&self, relationship_members: usize) {
        if relationship_members < SESSION_MEMBER_THRESHOLD {
            return;
        }
        if let Ok(mut slot) = self.session.try_borrow_mut() {
            slot.get_or_insert_with(|| self.archive.read_session());
        }
    }

    fn read(&self, name: &str) -> std::result::Result<Vec<u8>, soapberry_zip::Error> {
        match self.session.try_borrow_mut() {
            Ok(mut slot) => match slot.as_mut() {
                Some(session) => session.read(name),
                None => self.archive.read(name),
            },
            // Structural admission is sequential and never re-enters a read,
            // so the slot is always free here. Reading through the archive
            // when it is not keeps that property a performance assumption
            // rather than a panic; the two paths return the same value.
            Err(_) => self.archive.read(name),
        }
    }

    fn read_stored_borrowed<'a>(
        &'a self,
        _name: &str,
    ) -> std::result::Result<Option<&'a [u8]>, soapberry_zip::Error> {
        // Same reasoning as the plain positional archive: a borrowed payload
        // would not have a sound lifetime over a mutable or remote source.
        Ok(None)
    }
}

/// Reserved ZIP item name of the content types stream (ECMA-376 Part 2 §10.1.2.2).
pub(crate) const CONTENT_TYPES_MEMBER: &str = "[Content_Types].xml";

/// Serialized part with its content and relationships.
///
/// Represents a part as loaded from the physical package, before
/// being converted into a Part object.
#[derive(Debug)]
pub struct SerializedPart {
    /// The partname (URI) of this part
    pub partname: PackURI,

    /// The content type of this part
    pub content_type: String,

    /// The binary content of this part.
    ///
    /// The eager reader adopts the archive reader's shared decompression
    /// allocation, so passing this value onward does not clone the payload.
    /// An owned-source open instead records a deferred payload that inflates
    /// from the retained archive on first access.
    pub(crate) payload: PartPayload,

    /// Serialized relationships from this part
    /// Uses `SmallVec` for efficient storage of typically small relationship collections
    pub srels: SmallVec<[SerializedRelationship; 8]>,
}

impl SerializedPart {
    /// The part's payload, decoding it if the reader deferred it.
    ///
    /// The eager reader materializes every payload before it returns, so this
    /// is infallible in practice for a borrowed open. An owned-source open
    /// defers the payload into the retained archive, and this is where that
    /// decode — and its refusal — happens.
    ///
    /// # Errors
    ///
    /// Returns the refusal the deferred decode produced: a read-limit
    /// violation, an allocation failure, a cancellation, an I/O error, or a
    /// ZIP error for a corrupt member.
    pub fn blob(&self) -> Result<&[u8]> {
        self.payload.force().map(|blob| blob.as_slice())
    }

    /// The part's payload storage, without decoding it.
    #[cfg(test)]
    pub(crate) fn payload(&self) -> &PartPayload {
        &self.payload
    }
}

/// Structural information retained by the source-backed reader for one part.
#[derive(Debug)]
pub(crate) struct DeferredPart {
    pub(crate) partname: PackURI,
    pub(crate) content_type: String,
    pub(crate) srels: SmallVec<[SerializedRelationship; 8]>,
}

/// Facts collected while an admitted relationship manifest is parsed.
///
/// The source-backed topology validator uses these values to account for
/// untouched `.rels` members without decompressing them a second time.  The
/// record deliberately retains no XML bytes; the source relationship cache
/// remains a separate, eager-reader-only concern.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct RelationshipXmlMetrics {
    pub(crate) uncompressed_bytes: u64,
    pub(crate) event_count: u64,
    pub(crate) relationship_count: u64,
}

/// Fully validated package catalog whose ordinary part payloads remain in ZIP.
#[derive(Debug)]
pub(crate) struct SourceCatalog {
    pub(crate) pkg_srels: SmallVec<[SerializedRelationship; 8]>,
    pub(crate) parts: Vec<DeferredPart>,
    /// Sum of the admitted ordinary-part payload lengths.  The deferred
    /// classifier computes this while it already walks the central
    /// directory, so later source-backed materialization and projections do
    /// not need another package-wide metadata pass.
    pub(crate) declared_part_bytes: u64,
    /// Sum of every physical member's declared uncompressed bytes. The
    /// deferred classifier computes this alongside the central-directory
    /// admission walk so source-backed publication need not rescan the ZIP.
    pub(crate) declared_archive_bytes: u64,
    /// Aggregate declared bytes of admitted relationship XML members,
    /// retained from the relationship parser's existing admission counters.
    pub(crate) declared_relationship_xml_bytes: u64,
    /// Aggregate XML event count retained from that same relationship pass.
    pub(crate) declared_relationship_xml_events: u64,
    /// The parsed source manifest is retained with the admitted catalog so a
    /// later owning conversion can transfer its source binding without
    /// reparsing the manifest or reopening the archive.
    pub(crate) content_types: Arc<ContentTypeMap>,
    /// Metrics for each relationship owner whose manifest was admitted and
    /// parsed during catalog construction.  The package pseudo-part `/` is
    /// included when it has a `.rels` member.  The map is bounded by the
    /// admitted relationship-member limit and retains only scalar facts.
    pub(crate) relationship_xml_metrics: HashMap<PackURI, RelationshipXmlMetrics>,
    pub(crate) non_part_members: Vec<NonPartMember>,
    /// Exact spelling of the reserved content-types member in the source ZIP.
    pub(crate) content_types_member: String,
    /// Reference-compatible repairs applied while the catalog was admitted.
    pub(crate) tolerance_report: ToleranceReport,
}

/// Opaque, structurally validated information about an OPC package.
///
/// The catalog owns part names, content types, relationship manifests, and
/// non-part classification. It does not own or read ordinary part payloads.
/// Opening a catalog reads the ZIP directory, `[Content_Types].xml`, and the
/// relationship parts needed to validate the package topology; ordinary part
/// bytes remain unread and may still be compressed in the input source.
#[derive(Debug)]
pub struct PackageCatalog {
    source: SourceCatalog,
}

impl PackageCatalog {
    /// Return the number of ordinary OPC parts admitted by the catalog.
    ///
    /// Relationship parts are structural implementation details and are not
    /// counted as ordinary parts. This value is available without reading any
    /// ordinary part payload.
    #[must_use]
    pub fn part_count(&self) -> usize {
        self.source.parts.len()
    }

    /// Iterate over admitted ordinary-part content types without allocating.
    ///
    /// The iterator borrows strings owned by this catalog, has exactly
    /// [`Self::part_count`] items, and performs no ordinary payload reads.
    #[must_use]
    pub fn part_content_types(&self) -> impl ExactSizeIterator<Item = &str> {
        self.source
            .parts
            .iter()
            .map(|part| part.content_type.as_str())
    }
}

/// Adapt a mutable, seekable reader to the positional ZIP reader interface.
///
/// The adapter is intentionally private: a caller gets a catalog, not an
/// archive or a mutable reader handle. `try_borrow_mut` keeps malformed or
/// re-entrant use on an error path instead of allowing `RefCell` to panic.
struct BorrowedReaderAt<'a, R: ?Sized> {
    reader: RefCell<&'a mut R>,
}

impl<'a, R: ?Sized> BorrowedReaderAt<'a, R> {
    fn new(reader: &'a mut R) -> Self {
        Self {
            reader: RefCell::new(reader),
        }
    }
}

impl<R: Read + Seek + ?Sized> soapberry_zip::ReaderAt for BorrowedReaderAt<'_, R> {
    fn read_at(&self, buffer: &mut [u8], offset: u64) -> std::io::Result<usize> {
        let mut reader = self
            .reader
            .try_borrow_mut()
            .map_err(|_| std::io::Error::other("re-entrant borrowed ZIP reader access"))?;
        reader.seek(SeekFrom::Start(offset))?;
        let read = reader.read(buffer)?;
        if read > buffer.len() {
            return Err(std::io::Error::new(
                std::io::ErrorKind::InvalidData,
                format!(
                    "OPC source reader returned {read} bytes for a {}-byte read",
                    buffer.len()
                ),
            ));
        }
        Ok(read)
    }
}

/// Probe an OPC package from a mutable seekable reader under explicit limits.
///
/// The probe validates ZIP structure, content types, relationship manifests,
/// part-name admission, and declared part metadata. It reads structural
/// relationship and content-type members as needed, but never reads or
/// decompresses ordinary part payloads. The reader's cursor is restored to
/// its position on entry on both success and failure.
///
/// ZIP central-directory metadata, `[Content_Types].xml`, and relationship
/// manifests are read to build the same structural catalog used by the
/// source-backed reader. Ordinary part payloads are never read or
/// decompressed. The input is not copied into memory and no new OPC parser is
/// introduced.
///
/// The reader's cursor is restored to its original position on every returned
/// result. If probing fails and restoration also fails, the primary probe
/// error is returned. If probing succeeds but restoration fails, the
/// restoration I/O error is returned instead of the catalog.
pub fn probe_package_catalog_from_reader<R: Read + Seek + ?Sized>(
    reader: &mut R,
    limits: SourceLimits,
) -> Result<PackageCatalog> {
    let original_position = reader.stream_position().map_err(OpcError::from)?;
    let probe_result = (|| {
        let input_length = reader.seek(SeekFrom::End(0))?;
        limits.check_input_bytes(input_length)?;
        let archive =
            indexed_archive_with_limits(BorrowedReaderAt::new(reader), input_length, limits)?;
        // One sequential structural admission pass, one reset Deflate decoder.
        let source = PackageReader::source_catalog(&SessionedArchive::new(&archive), limits)?;
        Ok(PackageCatalog { source })
    })();

    let restore_result = reader.seek(SeekFrom::Start(original_position));
    match (probe_result, restore_result) {
        (Ok(catalog), Ok(_)) => Ok(catalog),
        (Ok(_catalog), Err(error)) => Err(OpcError::IoError(error)),
        (Err(error), _) => Err(error),
    }
}

/// Part names and content types admitted by the shared OPC catalog rules.
///
/// The eager reader and source-backed reader must agree on which physical ZIP
/// members are parts before either path performs payload work. Keeping the
/// relationship map with the admitted names also lets both paths consume the
/// same already-parsed relationship manifests without cloning them.
struct AdmittedParts {
    relationships: HashMap<String, SmallVec<[SerializedRelationship; 8]>>,
    typed_parts: Vec<(PackURI, String)>,
    declared_part_bytes: u64,
    declared_archive_bytes: u64,
}

#[derive(Clone, Copy)]
enum PartClassificationMode {
    Eager,
    Deferred,
}

impl PartClassificationMode {
    fn allocation_resource(self) -> &'static str {
        match self {
            Self::Eager => "OPC typed parts",
            Self::Deferred => "OPC deferred typed parts",
        }
    }

    const fn checks_declared_part_bytes(self) -> bool {
        matches!(self, Self::Deferred)
    }

    const fn checks_declared_archive_bytes(self) -> bool {
        matches!(self, Self::Deferred)
    }
}

/// Exact source-catalog phase used only by the validation entry point.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ValidationCatalogPhase {
    /// ZIP indexing and package-level admission.
    Ingress,
    /// `[Content_Types].xml` and physical part-catalog admission.
    Catalog,
    /// Relationship manifests loaded for the package and admitted typed parts.
    LoadedRelationships,
}

/// A source-catalog failure with validation-only phase provenance.
#[derive(Debug)]
pub(crate) struct ValidationCatalogError {
    pub(crate) phase: ValidationCatalogPhase,
    pub(crate) error: OpcError,
}

#[cfg(test)]
mod physical_part_tests {
    use super::PackageReader;
    use crate::{BlobPart, OpcPackage, PackURI, PackageWriter, SourceLimits};
    use std::sync::Arc;

    const ORPHAN_PART_NAME: &str = "/custom/orphan.xml";
    const ORPHAN_CONTENT: &[u8] = b"<extension xmlns=\"urn:litchi:test\">preserve me</extension>";

    #[test]
    fn recognizes_only_reserved_relationship_members() {
        assert!(PackageReader::is_relationship_member("_rels/.rels"));
        assert!(PackageReader::is_relationship_member(
            "word/_rels/document.xml.rels"
        ));
        assert!(!PackageReader::is_relationship_member("custom/data.rels"));
        assert!(!PackageReader::is_relationship_member("_rels/data.xml"));
    }

    #[test]
    fn preserves_unreferenced_physical_part_across_round_trip() {
        let mut source = OpcPackage::new();
        source.add_part(Box::new(BlobPart::new(
            PackURI::new(ORPHAN_PART_NAME).unwrap(),
            "application/vnd.litchi.extension+xml".to_string(),
            ORPHAN_CONTENT.to_vec(),
        )));

        let serialized = PackageWriter::to_bytes(&source).unwrap();
        let loaded = OpcPackage::from_bytes(&serialized, SourceLimits::default()).unwrap();
        let orphan = loaded
            .try_iter_parts()
            .find_map(|part| {
                let part = part.unwrap();
                (part.partname().as_str() == ORPHAN_PART_NAME).then_some(part)
            })
            .expect("unreferenced physical part must be loaded");
        assert_eq!(orphan.blob(), ORPHAN_CONTENT);

        let reserialized = PackageWriter::to_bytes(&loaded).unwrap();
        let reloaded = OpcPackage::from_bytes(&reserialized, SourceLimits::default()).unwrap();
        let surviving_orphan = reloaded
            .try_iter_parts()
            .find_map(|part| {
                let part = part.unwrap();
                (part.partname().as_str() == ORPHAN_PART_NAME).then_some(part)
            })
            .expect("unreferenced physical part must survive save and reopen");
        assert_eq!(surviving_orphan.blob(), ORPHAN_CONTENT);
    }

    #[test]
    fn eager_serialized_parts_retain_archive_payload_allocation() {
        let mut source = OpcPackage::new();
        source.add_part(Box::new(BlobPart::new(
            PackURI::new(ORPHAN_PART_NAME).unwrap(),
            "application/vnd.litchi.extension+xml".to_string(),
            ORPHAN_CONTENT.to_vec(),
        )));

        let serialized = PackageWriter::to_bytes(&source).unwrap();
        let physical =
            crate::phys_pkg::PhysPkgReader::new(&serialized, SourceLimits::default()).unwrap();
        let reader = PackageReader::from_phys_reader(&physical).unwrap();
        let archive_blob = physical.archive().read_shared("custom/orphan.xml").unwrap();
        let serialized_blob = reader
            .iter_sparts()
            .find(|spart| spart.partname.as_str() == ORPHAN_PART_NAME)
            .expect("unreferenced physical part must be loaded")
            .payload()
            .decoded()
            .expect("an eager read materializes every payload")
            .clone();

        assert!(Arc::ptr_eq(&archive_blob, &serialized_blob));
        let relationship_blob = physical.archive().read_shared("_rels/.rels").unwrap();
        let retained_relationships = reader
            .source_relationships
            .get(&PackURI::new("/").unwrap())
            .unwrap();
        assert!(Arc::ptr_eq(&relationship_blob, retained_relationships));
    }
}

/// Serialized relationship as read from a .rels file.
///
/// Contains all relationship information in string form, before
/// being converted into Relationship objects with resolved part references.
#[derive(Debug, Clone)]
pub struct SerializedRelationship {
    /// Base URI for resolving relative references
    pub base_uri: String,

    /// Full source part URI, when known.
    pub source_uri: Option<String>,

    /// Relationship ID (e.g., "rId1")
    pub r_id: String,

    /// Relationship type URI
    pub reltype: String,

    /// Target reference (relative URI or external URL)
    pub target_ref: String,

    /// Target mode (Internal or External)
    pub target_mode: TargetMode,
}

impl SerializedRelationship {
    /// Check if this is an external relationship.
    #[inline]
    #[must_use]
    pub fn is_external(&self) -> bool {
        self.target_mode == TargetMode::External
    }

    /// Get the target partname for internal relationships.
    ///
    /// Resolves the relative target reference against the base URI
    /// to produce an absolute `PackURI`.
    ///
    /// # Errors
    /// Returns an error for external relationships, for internal targets with no
    /// resolvable part path, or when the resolved name is not a valid `PackURI`.
    pub fn target_partname(&self) -> Result<PackURI> {
        if self.is_external() {
            return Err(OpcError::InvalidRelationship(
                "Cannot get target_partname for external relationship".to_string(),
            ));
        }
        let path = relationship_target_components(&self.target_ref).0;
        if path.is_empty() {
            return self
                .source_uri
                .as_deref()
                .filter(|source| *source != "/")
                .ok_or_else(|| {
                    OpcError::InvalidRelationship(
                        "Internal relationship target has no part path".to_string(),
                    )
                })
                .and_then(|source| PackURI::new(source).map_err(OpcError::InvalidPackUri));
        }
        PackURI::from_rel_ref(&self.base_uri, path).map_err(OpcError::InvalidPackUri)
    }
}

/// Package reader that provides access to serialized parts and relationships.
///
/// This is the main entry point for reading OPC packages. It handles parsing
/// the package structure, resolving relationships, and loading parts efficiently.
pub struct PackageReader {
    /// Policy used to admit the serialized package.
    read_limits: SourceLimits,
    /// Exact source bytes for the admitted content-types member. The bytes are
    /// already charged to the structural XML limit before they are retained.
    source_content_types_xml: Arc<Vec<u8>>,
    /// Parsed source declarations used to decide whether those bytes remain
    /// valid after a package edit.
    source_content_types: ContentTypeMap,
    /// Source XML retained only by eager ingress, within relationship read limits.
    source_relationships: HashMap<PackURI, Arc<Vec<u8>>>,
    /// Package-level relationships
    /// Uses `SmallVec` for efficient storage of typically small relationship collections
    pkg_srels: SmallVec<[SerializedRelationship; 8]>,

    /// All serialized parts in the package
    sparts: Vec<SerializedPart>,

    /// ZIP items that were present but are not OPC parts
    non_part_members: Vec<NonPartMember>,

    /// Reference-compatible repairs applied while the package was admitted.
    tolerance_report: ToleranceReport,
}

impl PackageReader {
    pub(crate) const fn read_limits(&self) -> SourceLimits {
        self.read_limits
    }

    /// Decode relationship XML for an owner under explicit source limits.
    ///
    /// The returned graph carries no source-replacement authority. Callers
    /// installing XML must still use a package-bound source token and validate
    /// their application's dependency closure.
    ///
    /// # Errors
    /// Returns an error for invalid XML, relationships, owner names, or limits.
    pub fn parse_owned_relationships(
        xml: &[u8],
        owner: &PackURI,
        limits: SourceLimits,
    ) -> Result<crate::Relationships> {
        crate::OwnedXmlPart::check_derived_capture_member_name(owner, limits)?;
        let relationship_uri = owner.rels_uri().map_err(OpcError::InvalidPackUri)?;
        crate::OwnedXmlPart::check_capture_size(&relationship_uri, xml.len(), limits)?;
        let mut ledger = RelationshipLedger::default();
        ledger.preflight_xml_bytes(limits, xml.len() as u64)?;
        ledger.retain_xml_bytes(limits, xml.len() as u64)?;
        // The owner's manifest was admitted, and its repairs recorded, when
        // the package was opened; an edit re-derives it under the same rules.
        let serialized = Self::parse_rels_xml_with_source(
            xml,
            owner.base_uri(),
            Some(owner.as_str()),
            limits,
            &mut ledger,
            &mut ToleranceReport::default(),
        )?;
        let mut relationships = if owner.as_str() == PACKAGE_URI {
            crate::Relationships::new(PACKAGE_URI.into())
        } else {
            crate::Relationships::for_source(owner)
        };
        relationships.try_reserve(serialized.len())?;
        for rel in serialized {
            relationships.try_add_source_relationship(
                rel.reltype,
                rel.target_ref,
                rel.r_id,
                rel.target_mode,
            )?;
        }
        Ok(relationships)
    }

    /// Open and parse an OPC package from a byte slice.
    ///
    /// Uses the eager payload path:
    /// 1. Decompress relationship manifests while admitting the catalog
    /// 2. Classify every physical member, including unreferenced Parts
    /// 3. Decompress all admitted Part payloads for the owning package
    ///
    /// # Arguments
    /// * `phys_reader` - Physical package reader for accessing ZIP contents
    ///
    /// # Returns
    /// A new `PackageReader` with all parts and relationships loaded
    ///
    /// # Errors
    /// Returns an error when the package violates the OPC specification (missing
    /// content types stream, malformed relationships manifest, invalid part
    /// names or content types), when a ZIP member cannot be read, or when any
    /// configured read limit is exceeded.
    pub fn from_phys_reader(phys_reader: &PhysPkgReader<'_>) -> Result<Self> {
        let archive = phys_reader.archive();
        let limits = phys_reader.limits();
        archive
            .validate_unencrypted_entries()
            .map_err(OpcError::from)?;
        limits.check(
            SourceLimitKind::Members,
            archive.len() as u64,
            limits.max_members() as u64,
        )?;

        let relationship_part_count = archive
            .file_names()
            .filter(|member_name| Self::is_relationship_member(member_name))
            .count();
        limits.check(
            SourceLimitKind::RelationshipParts,
            relationship_part_count as u64,
            limits.max_relationship_parts() as u64,
        )?;
        let mut relationship_ledger = RelationshipLedger::retaining_source();

        // Phase 1: Decompress and parse content types (on-demand)
        let content_types_member = Self::locate_content_types_member(archive)?;
        let content_types_metadata = archive.metadata(content_types_member)?;
        limits.check(
            SourceLimitKind::ContentTypesBytes,
            content_types_metadata.uncompressed_size(),
            limits.max_content_types_bytes() as u64,
        )?;
        let content_types_xml = read_structural_member(archive, content_types_member)?;
        let content_types = ContentTypeMap::from_xml_reporting(
            content_types_xml.as_bytes(),
            limits,
            &mut relationship_ledger.report,
        )?;
        let source_content_types_xml =
            content_types_xml.into_shared_with_resource("OPC retained content-types XML")?;

        // Phase 2: Get package-level relationships (on-demand decompression)
        let package_uri = PackURI::new(PACKAGE_URI).map_err(OpcError::InvalidPackUri)?;
        let pkg_srels =
            Self::load_rels_lazy(archive, &package_uri, limits, &mut relationship_ledger)?;

        // Phase 3: Load every physical part. Relationship traversal alone is
        // insufficient because OPC permits parts with no incoming relationship.
        let mut non_part_members = Vec::new();
        non_part_members
            .try_reserve(archive.len())
            .map_err(|source| allocation("OPC non-part members", source))?;
        let sparts = Self::load_parts_eager(
            archive,
            content_types_member,
            &pkg_srels,
            &content_types,
            &mut non_part_members,
            limits,
            &mut relationship_ledger,
            |names| Ok(archive.read_many_serial_shared(names)),
        )?;

        Ok(Self {
            read_limits: limits,
            source_content_types_xml,
            source_content_types: content_types,
            source_relationships: relationship_ledger.source_xml.unwrap_or_default(),
            pkg_srels,
            sparts,
            non_part_members,
            tolerance_report: relationship_ledger.report,
        })
    }

    /// Open an OPC package whose ordinary part payloads stay in the retained
    /// owned source archive until something asks for them.
    ///
    /// Structural admission is identical to [`Self::from_phys_reader`]:
    /// `[Content_Types].xml`, the package relationships, every part's
    /// relationship manifest, the part-name conflict rules and the declared
    /// part-byte limits are all read and charged here. What does not happen is
    /// the bulk inflation of the admitted payloads.
    ///
    /// # Errors
    ///
    /// Returns the same errors [`Self::from_phys_reader`] returns for every
    /// structural refusal. The refusals that a payload read produces — a
    /// corrupt Deflate stream, a CRC mismatch, an actual size that exceeds a
    /// declared one — move to the first access of the part that carries them.
    pub(crate) fn from_phys_reader_deferred(
        phys_reader: &PhysPkgReader<'_>,
        source: &Arc<Vec<u8>>,
    ) -> Result<Self> {
        let archive = phys_reader.archive();
        let limits = phys_reader.limits();
        // Every ingress refuses ZIP encryption before admitting structure,
        // exactly as the eager constructors do.
        archive
            .validate_unencrypted_entries()
            .map_err(OpcError::from)?;
        limits.check(
            SourceLimitKind::Members,
            archive.len() as u64,
            limits.max_members() as u64,
        )?;

        let relationship_part_count = archive
            .file_names()
            .filter(|member_name| Self::is_relationship_member(member_name))
            .count();
        limits.check(
            SourceLimitKind::RelationshipParts,
            relationship_part_count as u64,
            limits.max_relationship_parts() as u64,
        )?;
        // Retain the admitted relationship and content-types XML as the eager
        // constructors do, so a deferred package publishes an unchanged
        // member's exact source bytes and keeps its preservation provenance.
        let mut relationship_ledger = RelationshipLedger::retaining_source();

        let content_types_member = Self::locate_content_types_member(archive)?;
        let content_types_metadata = archive.metadata(content_types_member)?;
        limits.check(
            SourceLimitKind::ContentTypesBytes,
            content_types_metadata.uncompressed_size(),
            limits.max_content_types_bytes() as u64,
        )?;
        let content_types_xml = read_structural_member(archive, content_types_member)?;
        let content_types = ContentTypeMap::from_xml_reporting(
            content_types_xml.as_bytes(),
            limits,
            &mut relationship_ledger.report,
        )?;
        let source_content_types_xml =
            content_types_xml.into_shared_with_resource("OPC retained content-types XML")?;

        let package_uri = PackURI::new(PACKAGE_URI).map_err(OpcError::InvalidPackUri)?;
        let pkg_srels =
            Self::load_rels_lazy(archive, &package_uri, limits, &mut relationship_ledger)?;

        let mut non_part_members = Vec::new();
        non_part_members
            .try_reserve(archive.len())
            .map_err(|source| allocation("OPC non-part members", source))?;
        let sparts = Self::load_parts_deferred(
            archive,
            content_types_member,
            &pkg_srels,
            &content_types,
            &mut non_part_members,
            limits,
            &mut relationship_ledger,
            source,
        )?;

        Ok(Self {
            read_limits: limits,
            source_content_types_xml,
            source_content_types: content_types,
            source_relationships: relationship_ledger.source_xml.unwrap_or_default(),
            pkg_srels,
            sparts,
            non_part_members,
            tolerance_report: relationship_ledger.report,
        })
    }

    /// Open a physical package with an explicitly scheduled eager bulk-read session.
    ///
    /// Ordinary constructors call [`Self::from_phys_reader`] and remain serial.
    pub(crate) fn from_phys_reader_with_session(
        phys_reader: &PhysPkgReader<'_>,
        session: &OpenSession,
    ) -> Result<Self> {
        let archive = phys_reader.archive();
        let limits = phys_reader.limits();
        archive
            .validate_unencrypted_entries()
            .map_err(OpcError::from)?;
        limits.check(
            SourceLimitKind::Members,
            archive.len() as u64,
            limits.max_members() as u64,
        )?;

        let relationship_part_count = archive
            .file_names()
            .filter(|member_name| Self::is_relationship_member(member_name))
            .count();
        limits.check(
            SourceLimitKind::RelationshipParts,
            relationship_part_count as u64,
            limits.max_relationship_parts() as u64,
        )?;
        let mut relationship_ledger = RelationshipLedger::retaining_source();

        let content_types_member = Self::locate_content_types_member(archive)?;
        let content_types_metadata = archive.metadata(content_types_member)?;
        limits.check(
            SourceLimitKind::ContentTypesBytes,
            content_types_metadata.uncompressed_size(),
            limits.max_content_types_bytes() as u64,
        )?;
        let content_types_xml = read_structural_member(archive, content_types_member)?;
        let content_types = ContentTypeMap::from_xml_reporting(
            content_types_xml.as_bytes(),
            limits,
            &mut relationship_ledger.report,
        )?;
        let source_content_types_xml =
            content_types_xml.into_shared_with_resource("OPC retained content-types XML")?;

        let package_uri = PackURI::new(PACKAGE_URI).map_err(OpcError::InvalidPackUri)?;
        let pkg_srels =
            Self::load_rels_lazy(archive, &package_uri, limits, &mut relationship_ledger)?;

        let mut non_part_members = Vec::new();
        non_part_members
            .try_reserve(archive.len())
            .map_err(|source| allocation("OPC non-part members", source))?;
        let sparts = Self::load_parts_eager(
            archive,
            content_types_member,
            &pkg_srels,
            &content_types,
            &mut non_part_members,
            limits,
            &mut relationship_ledger,
            |names| {
                session.read_many(archive, names).map(|results| {
                    results
                        .into_iter()
                        .map(|(name, result)| (name, result.map(Arc::new)))
                        .collect()
                })
            },
        )?;

        Ok(Self {
            read_limits: limits,
            source_content_types_xml,
            source_content_types: content_types,
            source_relationships: relationship_ledger.source_xml.unwrap_or_default(),
            pkg_srels,
            sparts,
            non_part_members,
            tolerance_report: relationship_ledger.report,
        })
    }

    /// Resolve the ZIP item that holds the content types stream.
    ///
    /// The reserved name is `[Content_Types].xml`. ECMA-376 Part 2 §9.1.1.2 makes
    /// item-name comparison ASCII case-insensitive, so a package that stores the
    /// stream as `[content_types].xml` is still unambiguous; Apache POI resolves
    /// it the same way. Multiple ASCII-case-equivalent spellings are rejected
    /// because choosing one would make the package's manifest ambiguous.
    pub(crate) fn locate_content_types_member<A: ArchiveAccess + ?Sized>(
        archive: &A,
    ) -> Result<&str> {
        let mut found: Option<&str> = None;
        for name in archive.file_names() {
            if !name.eq_ignore_ascii_case(CONTENT_TYPES_MEMBER) {
                continue;
            }
            if let Some(existing) = found {
                return Err(OpcError::DuplicateContentTypesMember {
                    existing: existing.to_string(),
                    candidate: name.to_string(),
                });
            }
            found = Some(name);
        }
        found.ok_or_else(|| OpcError::PartNotFound(CONTENT_TYPES_MEMBER.to_string()))
    }

    /// Parse relationships XML into `SerializedRelationship` structs.
    #[cfg(test)]
    fn parse_rels_xml(
        rels_xml: &[u8],
        base_uri: &str,
    ) -> Result<SmallVec<[SerializedRelationship; 8]>> {
        let limits = SourceLimits::default();
        let mut ledger = RelationshipLedger::default();
        ledger.preflight_xml_bytes(limits, rels_xml.len() as u64)?;
        ledger.retain_xml_bytes(limits, rels_xml.len() as u64)?;
        Self::parse_rels_xml_with_source(
            rels_xml,
            base_uri,
            None,
            limits,
            &mut ledger,
            &mut ToleranceReport::default(),
        )
    }

    /// Parse one relationships manifest, recording every reference-compatible
    /// repair into `report` with `source_uri` (or `base_uri`) as its part.
    fn parse_rels_xml_with_source(
        rels_xml: &[u8],
        base_uri: &str,
        source_uri: Option<&str>,
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
        report: &mut ToleranceReport,
    ) -> Result<SmallVec<[SerializedRelationship; 8]>> {
        let mut srels = SmallVec::new();
        let mut reader = NsReader::from_reader(rels_xml);
        reader.config_mut().trim_text(true);
        reader.config_mut().check_end_names = true;
        let mut depth = 0usize;
        let mut root_seen = false;
        let mut ids = HashSet::new();
        let mut events = 0usize;
        let owner = source_uri.unwrap_or(base_uri);
        // While an unknown element's subtree is skipped, the depth of that
        // element; everything nested in it is ignored with it.
        let mut skip_from: Option<usize> = None;
        // The `Id` of the open (non-empty) `Relationship`, for locating
        // defects inside it.
        let mut open_relationship: Option<String> = None;

        loop {
            events = checked_increment(events, limits.max_events(), SourceLimitKind::Events)?;
            ledger.add_event(limits)?;
            let decoder = reader.decoder();
            let (resolved_namespace, event) = reader.read_resolved_event()?;
            match event {
                Event::Start(element) => {
                    let next_depth =
                        checked_increment(depth, limits.max_depth(), SourceLimitKind::Depth)?;
                    if skip_from.is_none() {
                        match inspect_relationship_element(
                            &mut srels,
                            &mut ids,
                            &resolved_namespace,
                            &element,
                            decoder,
                            base_uri,
                            source_uri,
                            depth,
                            &mut root_seen,
                            open_relationship.as_deref(),
                            limits,
                            ledger,
                            report,
                        )? {
                            InspectedRelationship::Root => {},
                            InspectedRelationship::Stored => {
                                open_relationship = srels.last().map(|rel| rel.r_id.clone());
                            },
                            InspectedRelationship::Discarded(id) => open_relationship = Some(id),
                            InspectedRelationship::Skipped => skip_from = Some(depth),
                        }
                    }
                    depth = next_depth;
                },
                Event::Empty(element) => {
                    if skip_from.is_none() {
                        let _ = inspect_relationship_element(
                            &mut srels,
                            &mut ids,
                            &resolved_namespace,
                            &element,
                            decoder,
                            base_uri,
                            source_uri,
                            depth,
                            &mut root_seen,
                            open_relationship.as_deref(),
                            limits,
                            ledger,
                            report,
                        )?;
                    }
                },
                Event::End(_) => {
                    depth = depth.checked_sub(1).ok_or_else(|| {
                        OpcError::InvalidRelationshipsManifest(
                            "unmatched closing element".to_string(),
                        )
                    })?;
                    if skip_from == Some(depth) {
                        skip_from = None;
                    } else if skip_from.is_none() && depth == 1 {
                        open_relationship = None;
                    }
                },
                // Character data is ignored by Apache POI and LibreOffice
                // alike; it is recorded, not stored.
                // Whitespace-only text never reaches here (`trim_text`).
                Event::Text(text) if !text.as_ref().is_empty() => {
                    if skip_from.is_none() {
                        report.record(
                            RelationshipDefect::UnexpectedContent,
                            owner,
                            open_relationship.as_deref(),
                            Some(TEXT_NODE),
                        );
                    }
                },
                Event::CData(data) => {
                    if skip_from.is_none() && !data.as_ref().iter().all(u8::is_ascii_whitespace) {
                        report.record(
                            RelationshipDefect::UnexpectedContent,
                            owner,
                            open_relationship.as_deref(),
                            Some(CDATA_NODE),
                        );
                    }
                },
                // A DTD stays fatal: Apache POI disallows DOCTYPE outright,
                // and entity declarations are a parser-security surface.
                Event::DocType(_) => {
                    return Err(OpcError::InvalidRelationshipsManifest(
                        "DTDs are not permitted in relationships parts".to_string(),
                    ));
                },
                Event::Eof => break,
                Event::Text(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::GeneralRef(_) => {},
            }
        }

        if !root_seen || depth != 0 {
            return Err(OpcError::InvalidRelationshipsManifest(
                "missing or unclosed Relationships root".to_string(),
            ));
        }
        if base_uri == "/"
            && srels
                .iter()
                .filter(|relationship| is_core_properties_relationship(&relationship.reltype))
                .count()
                > 1
        {
            return Err(OpcError::MultipleCorePropertiesRelationships);
        }
        Ok(srels)
    }

    /// Load relationships using lazy on-demand decompression.
    ///
    /// Decompresses and parses the relationships file for a given source URI.
    /// The result is cached by the lazy archive reader for subsequent access.
    fn load_rels_lazy<A: ArchiveAccess + ?Sized>(
        archive: &A,
        source_uri: &PackURI,
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
    ) -> Result<SmallVec<[SerializedRelationship; 8]>> {
        let rels_uri = source_uri.rels_uri().map_err(OpcError::InvalidPackUri)?;
        let rels_path = rels_uri.membername();

        match archive.metadata(rels_path) {
            Ok(metadata) => {
                ledger.preflight_xml_bytes(limits, metadata.uncompressed_size())?;
                let rels_xml = read_structural_member(archive, rels_path)?;
                ledger.retain_xml_bytes(limits, rels_xml.as_bytes().len() as u64)?;
                let event_start = ledger.xml_events;
                let mut report = ToleranceReport::default();
                let relationships = Self::parse_rels_xml_with_source(
                    rels_xml.as_bytes(),
                    source_uri.base_uri(),
                    Some(source_uri.as_str()),
                    limits,
                    ledger,
                    &mut report,
                )?;
                // An owner can be read more than once while the graph and the
                // typed-part catalog are assembled; its repairs are recorded
                // once, alongside its metrics.
                if !ledger.relationship_xml_metrics.contains_key(source_uri) {
                    ledger.report.absorb(report);
                }
                let event_count = ledger.xml_events.checked_sub(event_start).ok_or_else(|| {
                    OpcError::InvalidRelationshipsManifest(
                        "relationship XML event metrics underflow".to_string(),
                    )
                })?;
                let relationship_count = u64::try_from(relationships.len()).map_err(|_| {
                    OpcError::InvalidRelationshipsManifest(
                        "relationship count exceeds u64 metrics range".to_string(),
                    )
                })?;
                ledger.record_relationship_xml_metrics(
                    source_uri,
                    RelationshipXmlMetrics {
                        uncompressed_bytes: metadata.uncompressed_size(),
                        event_count,
                        relationship_count,
                    },
                    limits,
                )?;
                if let Some(source_xml) = ledger.source_xml.as_mut() {
                    source_xml
                        .try_reserve(1)
                        .map_err(|source| allocation("OPC relationship XML owners", source))?;
                    source_xml.insert(source_uri.clone(), rels_xml.into_shared()?);
                }
                Ok(relationships)
            },
            Err(error) if is_member_missing(&error) => Ok(SmallVec::new()),
            Err(error) => Err(error.into()),
        }
    }

    /// Load all physical parts using parallel decompression.
    ///
    /// The ZIP members are the authority on which parts exist (ECMA-376 Part 2
    /// §10.1.3): relationships are edges recorded on their source part, not
    /// evidence that a target part is present. The phases are:
    /// 1. Walk the relationship graph to validate targets and learn which part
    ///    names the package refers to.
    /// 2. Classify every ZIP member into a part or a reported non-part member.
    /// 3. Check the resulting part-name collection for OPC name conflicts.
    /// 4. Decompress all part contents in parallel.
    fn load_parts_eager<A, ReadMany>(
        archive: &A,
        content_types_member: &str,
        pkg_srels: &[SerializedRelationship],
        content_types: &ContentTypeMap,
        non_part_members: &mut Vec<NonPartMember>,
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
        read_many: ReadMany,
    ) -> Result<Vec<SerializedPart>>
    where
        A: ArchiveAccess + ?Sized,
        ReadMany: for<'name> FnOnce(
            &'name [&'name str],
        ) -> Result<
            Vec<(
                &'name str,
                std::result::Result<Arc<Vec<u8>>, soapberry_zip::Error>,
            )>,
        >,
    {
        let relationships = Self::walk_relationship_graph(archive, pkg_srels, limits, ledger)?;
        let AdmittedParts {
            mut relationships,
            typed_parts,
            declared_part_bytes: _,
            declared_archive_bytes: _,
        } = Self::classify_part_members(
            archive,
            content_types_member,
            relationships,
            content_types,
            non_part_members,
            limits,
            PartClassificationMode::Eager,
            &mut ledger.report,
        )?;

        // Phase 4: parallel decompression of every admitted part.
        let mut member_names = Vec::new();
        member_names
            .try_reserve_exact(typed_parts.len())
            .map_err(|source| allocation("OPC member-name batch", source))?;
        member_names.extend(
            typed_parts
                .iter()
                .map(|(partname, _)| partname.membername()),
        );
        let _ = Self::check_declared_part_bytes(archive, &typed_parts, limits)?;
        // Reserve both output structures before any payload result is
        // processed. The ordered slots replace the old name-keyed map: they
        // retain the bulk reader's short/extra and duplicate-name behavior
        // without allocating an owned String for every successful result.
        let mut sparts = Vec::new();
        sparts
            .try_reserve_exact(typed_parts.len())
            .map_err(|source| allocation("OPC serialized parts", source))?;
        let mut ordered_blobs: Vec<Option<Arc<Vec<u8>>>> = Vec::new();
        ordered_blobs
            .try_reserve_exact(typed_parts.len())
            .map_err(|source| allocation("OPC ordered part payloads", source))?;
        ordered_blobs.resize_with(typed_parts.len(), || None);

        let mut retained_part_bytes = 0u64;
        for (result_index, (member_name, result)) in
            read_many(&member_names)?.into_iter().enumerate()
        {
            let blob = result?;
            limits.check(
                SourceLimitKind::PartBytes,
                blob.len() as u64,
                limits.max_part_bytes(),
            )?;
            retained_part_bytes = checked_add(
                retained_part_bytes,
                blob.len() as u64,
                SourceLimitKind::TotalPartBytes,
                limits.max_total_part_bytes(),
            )?;

            // Normal readers return results in request order. Resolve by name
            // as a compatibility guard so a short, extra, reordered, or
            // duplicate result set has the same last-write-wins behavior as
            // the former decompressed map. The fast path avoids a scan for
            // the normal ordered result set.
            let payload_index = if member_names.get(result_index).copied() == Some(member_name) {
                Some(result_index)
            } else {
                member_names
                    .iter()
                    .position(|candidate| *candidate == member_name)
            };
            if let Some(payload_index) = payload_index {
                ordered_blobs[payload_index] = Some(blob);
            }
        }

        // Phase 5: build SerializedPart structures (take ownership, no cloning).
        // All bulk results have been checked above before a lazy relationship
        // read can fail, preserving payload-error precedence.
        for (part_index, (partname, content_type)) in typed_parts.into_iter().enumerate() {
            let srels = match relationships.remove(partname.as_str()) {
                Some(srels) => srels,
                None => Self::load_rels_lazy(archive, &partname, limits, ledger)?,
            };
            let blob = ordered_blobs[part_index]
                .take()
                .ok_or_else(|| OpcError::PartNotFound(partname.to_string()))?;
            sparts.push(SerializedPart {
                partname,
                content_type,
                payload: PartPayload::ready(blob),
                srels,
            });
        }

        Ok(sparts)
    }

    /// Admit every part exactly as [`Self::load_parts_eager`] does, but record
    /// a deferred payload for each instead of inflating it.
    ///
    /// The classification mode, the batch declared-size pass and the
    /// relationship reads are the eager path's, in the eager path's order, so
    /// every refusal that fires before the bulk read still fires here, at the
    /// same point, with the same value. Only the bulk read and the
    /// **actual**-size charge that follows it move: they become the first
    /// access to each part.
    fn load_parts_deferred<A>(
        archive: &A,
        content_types_member: &str,
        pkg_srels: &[SerializedRelationship],
        content_types: &ContentTypeMap,
        non_part_members: &mut Vec<NonPartMember>,
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
        source: &Arc<Vec<u8>>,
    ) -> Result<Vec<SerializedPart>>
    where
        A: ArchiveAccess + ?Sized,
    {
        let relationships = Self::walk_relationship_graph(archive, pkg_srels, limits, ledger)?;
        let AdmittedParts {
            mut relationships,
            typed_parts,
            declared_part_bytes: _,
            declared_archive_bytes: _,
        } = Self::classify_part_members(
            archive,
            content_types_member,
            relationships,
            content_types,
            non_part_members,
            limits,
            PartClassificationMode::Eager,
            &mut ledger.report,
        )?;

        // The declared-size pass stays exactly where the eager reader runs it:
        // before any payload work, against the central directory, charging
        // `PartBytes` per part and `TotalPartBytes` in aggregate.
        let _ = Self::check_declared_part_bytes(archive, &typed_parts, limits)?;

        let deferred_source = Arc::new(DeferredPartSource::new(Arc::clone(source), limits));
        let mut sparts = Vec::new();
        sparts
            .try_reserve_exact(typed_parts.len())
            .map_err(|source| allocation("OPC serialized parts", source))?;
        for (partname, content_type) in typed_parts {
            let srels = match relationships.remove(partname.as_str()) {
                Some(srels) => srels,
                None => Self::load_rels_lazy(archive, &partname, limits, ledger)?,
            };
            let declared_len = archive.metadata(partname.membername())?.uncompressed_size();
            let mut member = String::new();
            member
                .try_reserve_exact(partname.membername().len())
                .map_err(|source| allocation("OPC deferred part member name", source))?;
            member.push_str(partname.membername());
            sparts.push(SerializedPart {
                partname,
                content_type,
                payload: PartPayload::deferred(
                    &deferred_source,
                    member.into_boxed_str(),
                    declared_len,
                ),
                srels,
            });
        }

        Ok(sparts)
    }

    /// Perform the same structural admission as [`Self::load_parts_eager`]
    /// without reading ordinary part payloads.  This is deliberately kept next
    /// to the eager path so content-type, relationship, classification, and
    /// name-conflict semantics cannot drift between the two ingress modes.
    fn load_part_catalog<A: ArchiveAccess + ?Sized>(
        archive: &A,
        content_types_member: &str,
        pkg_srels: &[SerializedRelationship],
        content_types: &ContentTypeMap,
        non_part_members: &mut Vec<NonPartMember>,
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
    ) -> Result<(Vec<DeferredPart>, u64, u64)> {
        let relationships = Self::walk_relationship_graph(archive, pkg_srels, limits, ledger)?;
        let AdmittedParts {
            mut relationships,
            typed_parts,
            declared_part_bytes,
            declared_archive_bytes,
        } = Self::classify_part_members(
            archive,
            content_types_member,
            relationships,
            content_types,
            non_part_members,
            limits,
            PartClassificationMode::Deferred,
            &mut ledger.report,
        )?;

        let mut parts = Vec::new();
        parts
            .try_reserve_exact(typed_parts.len())
            .map_err(|source| allocation("OPC deferred parts", source))?;
        for (partname, content_type) in typed_parts {
            let srels = match relationships.remove(partname.as_str()) {
                Some(srels) => srels,
                None => Self::load_rels_lazy(archive, &partname, limits, ledger)?,
            };
            parts.push(DeferredPart {
                partname,
                content_type,
                srels,
            });
        }
        Ok((parts, declared_part_bytes, declared_archive_bytes))
    }

    /// Classify every physical member and enforce the OPC part-name rules.
    ///
    /// This is the shared admission step for eager and source-backed opens.
    /// It deliberately does not inspect ordinary payloads; callers decide
    /// whether to read them after this catalog has been admitted.
    fn classify_part_members<A: ArchiveAccess + ?Sized>(
        archive: &A,
        content_types_member: &str,
        relationships: HashMap<String, SmallVec<[SerializedRelationship; 8]>>,
        content_types: &ContentTypeMap,
        non_part_members: &mut Vec<NonPartMember>,
        limits: SourceLimits,
        mode: PartClassificationMode,
        report: &mut ToleranceReport,
    ) -> Result<AdmittedParts> {
        let mut index = PartNameIndex::try_with_capacity(archive.len())?;
        let mut typed_parts: Vec<(PackURI, String)> = Vec::new();
        typed_parts
            .try_reserve(archive.len())
            .map_err(|source| allocation(mode.allocation_resource(), source))?;
        let mut declared_part_bytes = 0u64;
        let mut declared_archive_bytes = 0u64;

        for member_name in archive.file_names() {
            if mode.checks_declared_archive_bytes() {
                declared_archive_bytes = checked_add(
                    declared_archive_bytes,
                    archive.metadata(member_name)?.uncompressed_size(),
                    SourceLimitKind::AggregateBytes,
                    limits.max_aggregate_bytes(),
                )?;
            }
            if member_name.is_empty()
                || member_name.ends_with('/')
                || member_name == content_types_member
            {
                continue;
            }

            if Self::relationship_part_has_relationships(member_name) {
                return Err(OpcError::RelationshipPartCannotBeSource(
                    member_name.to_string(),
                ));
            }

            let max_member_name_bytes =
                usize::try_from(limits.max_archive_member_name_bytes()).unwrap_or(usize::MAX);
            let Some(partname) = part_name_for_member(member_name, max_member_name_bytes) else {
                non_part_members.push(NonPartMember::new(
                    member_name,
                    NonPartReason::UnmappablePartName,
                )?);
                continue;
            };

            let is_relationship_part = Self::is_relationship_member(partname.membername());
            let content_type = if is_relationship_part {
                Self::relationship_part_content_type(content_types, &partname, report)?
            } else {
                match content_types.get(&partname) {
                    Ok(content_type) => content_type,
                    // An untyped item that nothing refers to is archive junk,
                    // not a non-conforming part (ECMA-376 Part 2 §10.1.2.2).
                    Err(OpcError::ContentTypeNotFound(_))
                        if !relationships.contains_key(partname.as_str()) =>
                    {
                        non_part_members.push(NonPartMember::new(
                            member_name,
                            NonPartReason::UntypedAndUnreferenced,
                        )?);
                        continue;
                    },
                    Err(error) => return Err(error),
                }
            };

            // Relationship parts are named parts for conflict purposes even
            // though they are surfaced through their source part, not on
            // their own.
            index.insert(&partname)?;
            if !is_relationship_part {
                let part_count = checked_increment(
                    typed_parts.len(),
                    limits.max_parts(),
                    SourceLimitKind::Parts,
                )?;
                debug_assert_eq!(part_count, typed_parts.len() + 1);
                if mode.checks_declared_part_bytes() {
                    Self::check_declared_part_bytes_for_member(
                        archive,
                        &partname,
                        &mut declared_part_bytes,
                        limits,
                    )?;
                }
                typed_parts.push((partname, content_type));
            }
        }

        Ok(AdmittedParts {
            relationships,
            typed_parts,
            declared_part_bytes,
            declared_archive_bytes,
        })
    }

    /// Check declared payload sizes for all admitted ordinary parts.
    ///
    /// Central-directory metadata is enough for this admission check and does
    /// not materialize a member. Both eager and deferred readers therefore
    /// charge the same per-part and aggregate limits before choosing whether
    /// to read payload bytes.
    fn check_declared_part_bytes<A: ArchiveAccess + ?Sized>(
        archive: &A,
        typed_parts: &[(PackURI, String)],
        limits: SourceLimits,
    ) -> Result<u64> {
        let mut declared_part_bytes = 0u64;
        for (partname, _) in typed_parts {
            Self::check_declared_part_bytes_for_member(
                archive,
                partname,
                &mut declared_part_bytes,
                limits,
            )?;
        }
        Ok(declared_part_bytes)
    }

    fn check_declared_part_bytes_for_member<A: ArchiveAccess + ?Sized>(
        archive: &A,
        partname: &PackURI,
        declared_part_bytes: &mut u64,
        limits: SourceLimits,
    ) -> Result<()> {
        let declared = archive.metadata(partname.membername())?.uncompressed_size();
        limits.check(
            SourceLimitKind::PartBytes,
            declared,
            limits.max_part_bytes(),
        )?;
        *declared_part_bytes = checked_add(
            *declared_part_bytes,
            declared,
            SourceLimitKind::TotalPartBytes,
            limits.max_total_part_bytes(),
        )?;
        Ok(())
    }

    fn load_part_catalog_for_validation<A: ArchiveAccess + ?Sized>(
        archive: &A,
        content_types_member: &str,
        pkg_srels: &[SerializedRelationship],
        content_types: &ContentTypeMap,
        non_part_members: &mut Vec<NonPartMember>,
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
    ) -> std::result::Result<(Vec<DeferredPart>, u64, u64), ValidationCatalogError> {
        let phase = |phase, error| ValidationCatalogError { phase, error };
        let relationships = Self::walk_relationship_graph(archive, pkg_srels, limits, ledger)
            .map_err(|error| phase(ValidationCatalogPhase::LoadedRelationships, error))?;
        let AdmittedParts {
            mut relationships,
            typed_parts,
            declared_part_bytes,
            declared_archive_bytes,
        } = Self::classify_part_members(
            archive,
            content_types_member,
            relationships,
            content_types,
            non_part_members,
            limits,
            PartClassificationMode::Deferred,
            &mut ledger.report,
        )
        .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;

        let mut parts = Vec::new();
        parts
            .try_reserve_exact(typed_parts.len())
            .map_err(|source| allocation("OPC deferred parts", source))
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        for (partname, content_type) in typed_parts {
            let srels = match relationships.remove(partname.as_str()) {
                Some(srels) => srels,
                None => Self::load_rels_lazy(archive, &partname, limits, ledger)
                    .map_err(|error| phase(ValidationCatalogPhase::LoadedRelationships, error))?,
            };
            parts.push(DeferredPart {
                partname,
                content_type,
                srels,
            });
        }
        Ok((parts, declared_part_bytes, declared_archive_bytes))
    }

    pub(crate) fn source_catalog<A: ArchiveAccess + ?Sized>(
        archive: &A,
        limits: SourceLimits,
    ) -> Result<SourceCatalog> {
        archive
            .validate_unencrypted_entries()
            .map_err(OpcError::from)?;
        limits.check(
            SourceLimitKind::Members,
            archive.len() as u64,
            limits.max_members() as u64,
        )?;
        let relationship_part_count = archive
            .file_names()
            .filter(|member_name| Self::is_relationship_member(member_name))
            .count();
        limits.check(
            SourceLimitKind::RelationshipParts,
            relationship_part_count as u64,
            limits.max_relationship_parts() as u64,
        )?;
        // The count above is exactly the number of `.rels` members this pass
        // will read; hand it to the accessor before the first read.
        archive.note_relationship_member_count(relationship_part_count);
        let mut ledger = RelationshipLedger::default();
        let content_types_member = Self::locate_content_types_member(archive)?;
        let content_types_metadata = archive.metadata(content_types_member)?;
        limits.check(
            SourceLimitKind::ContentTypesBytes,
            content_types_metadata.uncompressed_size(),
            limits.max_content_types_bytes() as u64,
        )?;
        let content_types_xml = read_structural_member(archive, content_types_member)?;
        let content_types = ContentTypeMap::from_xml_reporting(
            content_types_xml.as_bytes(),
            limits,
            &mut ledger.report,
        )?;
        let package_uri = PackURI::new(PACKAGE_URI).map_err(OpcError::InvalidPackUri)?;
        let pkg_srels = Self::load_rels_lazy(archive, &package_uri, limits, &mut ledger)?;
        let mut non_part_members = Vec::new();
        non_part_members
            .try_reserve(archive.len())
            .map_err(|source| allocation("OPC non-part members", source))?;
        let (parts, declared_part_bytes, declared_archive_bytes) = Self::load_part_catalog(
            archive,
            content_types_member,
            &pkg_srels,
            &content_types,
            &mut non_part_members,
            limits,
            &mut ledger,
        )?;
        let (declared_relationship_xml_bytes, declared_relationship_xml_events) =
            relationship_xml_totals(&ledger.relationship_xml_metrics, limits)?;
        Ok(SourceCatalog {
            pkg_srels,
            parts,
            declared_part_bytes,
            declared_archive_bytes,
            declared_relationship_xml_bytes,
            declared_relationship_xml_events,
            content_types: Arc::new(content_types),
            relationship_xml_metrics: ledger.relationship_xml_metrics,
            non_part_members,
            content_types_member: content_types_member.to_string(),
            tolerance_report: ledger.report,
        })
    }

    /// Source-backed catalog admission with exact validation-only phase
    /// provenance. Ordinary package opens continue to use [`Self::source_catalog`].
    pub(crate) fn source_catalog_for_validation<A: ArchiveAccess + ?Sized>(
        archive: &A,
        limits: SourceLimits,
    ) -> std::result::Result<SourceCatalog, ValidationCatalogError> {
        let phase = |phase, error| ValidationCatalogError { phase, error };
        archive
            .validate_unencrypted_entries()
            .map_err(OpcError::from)
            .map_err(|error| phase(ValidationCatalogPhase::Ingress, error))?;
        limits
            .check(
                SourceLimitKind::Members,
                archive.len() as u64,
                limits.max_members() as u64,
            )
            .map_err(|error| phase(ValidationCatalogPhase::Ingress, error))?;
        let relationship_part_count = archive
            .file_names()
            .filter(|member_name| Self::is_relationship_member(member_name))
            .count();
        limits
            .check(
                SourceLimitKind::RelationshipParts,
                relationship_part_count as u64,
                limits.max_relationship_parts() as u64,
            )
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        // The count above is exactly the number of `.rels` members this pass
        // will read; hand it to the accessor before the first read.
        archive.note_relationship_member_count(relationship_part_count);
        let mut ledger = RelationshipLedger::default();
        let content_types_member = Self::locate_content_types_member(archive)
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        let content_types_metadata = archive
            .metadata(content_types_member)
            .map_err(OpcError::from)
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        limits
            .check(
                SourceLimitKind::ContentTypesBytes,
                content_types_metadata.uncompressed_size(),
                limits.max_content_types_bytes() as u64,
            )
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        let content_types_xml = read_structural_member(archive, content_types_member)
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        let content_types = ContentTypeMap::from_xml_reporting(
            content_types_xml.as_bytes(),
            limits,
            &mut ledger.report,
        )
        .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        let package_uri = PackURI::new(PACKAGE_URI)
            .map_err(OpcError::InvalidPackUri)
            .map_err(|error| phase(ValidationCatalogPhase::Ingress, error))?;
        let pkg_srels = Self::load_rels_lazy(archive, &package_uri, limits, &mut ledger)
            .map_err(|error| phase(ValidationCatalogPhase::LoadedRelationships, error))?;
        let mut non_part_members = Vec::new();
        non_part_members
            .try_reserve(archive.len())
            .map_err(|source| allocation("OPC non-part members", source))
            .map_err(|error| phase(ValidationCatalogPhase::Catalog, error))?;
        let (parts, declared_part_bytes, declared_archive_bytes) =
            Self::load_part_catalog_for_validation(
                archive,
                content_types_member,
                &pkg_srels,
                &content_types,
                &mut non_part_members,
                limits,
                &mut ledger,
            )?;
        let (declared_relationship_xml_bytes, declared_relationship_xml_events) =
            relationship_xml_totals(&ledger.relationship_xml_metrics, limits).map_err(|error| {
                ValidationCatalogError {
                    phase: ValidationCatalogPhase::LoadedRelationships,
                    error,
                }
            })?;
        Ok(SourceCatalog {
            pkg_srels,
            parts,
            declared_part_bytes,
            declared_archive_bytes,
            declared_relationship_xml_bytes,
            declared_relationship_xml_events,
            content_types: Arc::new(content_types),
            relationship_xml_metrics: ledger.relationship_xml_metrics,
            non_part_members,
            content_types_member: content_types_member.to_string(),
            tolerance_report: ledger.report,
        })
    }

    /// Walk the relationship graph, returning each visited part name with its
    /// own relationships.
    ///
    /// Only small `.rels` members are decompressed. A target that has no ZIP
    /// member is still visited: OPC defines no rule requiring a relationship
    /// target to resolve, and the dangling relationship stays visible on its
    /// source part.
    fn walk_relationship_graph<A: ArchiveAccess + ?Sized>(
        archive: &A,
        pkg_srels: &[SerializedRelationship],
        limits: SourceLimits,
        ledger: &mut RelationshipLedger,
    ) -> Result<HashMap<String, SmallVec<[SerializedRelationship; 8]>>> {
        let mut visited: HashMap<String, SmallVec<[SerializedRelationship; 8]>> = HashMap::new();
        visited
            .try_reserve(pkg_srels.len())
            .map_err(|source| allocation("OPC relationship graph", source))?;
        let mut work_queue: Vec<PackURI> = Vec::new();
        work_queue
            .try_reserve(pkg_srels.len())
            .map_err(|source| allocation("OPC relationship work queue", source))?;
        for srel in pkg_srels {
            Self::enqueue_target(
                srel,
                &mut visited,
                &mut work_queue,
                limits,
                &mut ledger.report,
            )?;
        }

        while let Some(partname) = work_queue.pop() {
            let part_srels = Self::load_rels_lazy(archive, &partname, limits, ledger)?;
            for child_srel in &part_srels {
                Self::enqueue_target(
                    child_srel,
                    &mut visited,
                    &mut work_queue,
                    limits,
                    &mut ledger.report,
                )?;
            }
            // `enqueue_target` is the only producer of this queue and it inserts
            // the node before pushing it, so the slot already exists and the
            // graph does not have to allocate a second copy of the name to find
            // it. The fallback keeps the original `insert` for the unreachable
            // case where the node is absent, so the map is populated the same
            // way either path is taken.
            match visited.get_mut(partname.as_str()) {
                Some(slot) => *slot = part_srels,
                None => {
                    visited.insert(partname.to_string(), part_srels);
                },
            }
        }

        Ok(visited)
    }

    /// Queue an internal relationship target for traversal, once.
    ///
    /// A target that cannot be resolved to a part name — a literal space or
    /// backslash, an absolute URI, a `..` escaping the package root — is a
    /// producer-rule violation (ECMA-376 Part 2 §9.1.1.1) with no consumer
    /// directive. Like a dangling target, the relationship stays visible on
    /// its source but is not followed, and the repair is recorded; Apache POI
    /// substitutes a dummy URI and Word opens the file with the link dead.
    fn enqueue_target(
        srel: &SerializedRelationship,
        visited: &mut HashMap<String, SmallVec<[SerializedRelationship; 8]>>,
        work_queue: &mut Vec<PackURI>,
        limits: SourceLimits,
        report: &mut ToleranceReport,
    ) -> Result<()> {
        if srel.is_external() {
            return Ok(());
        }
        let partname = match srel.target_partname() {
            Ok(partname) => partname,
            Err(OpcError::InvalidPackUri(_) | OpcError::InvalidRelationship(_)) => {
                report.record(
                    RelationshipDefect::UnresolvableTarget,
                    srel.source_uri.as_deref().unwrap_or(&srel.base_uri),
                    Some(&srel.r_id),
                    Some(&srel.target_ref),
                );
                return Ok(());
            },
            Err(error) => return Err(error),
        };
        limits.check(
            SourceLimitKind::RelationshipTargetBytes,
            partname.as_str().len() as u64,
            limits.max_relationship_target_bytes() as u64,
        )?;
        if visited.contains_key(partname.as_str()) {
            return Ok(());
        }
        checked_increment(
            visited.len(),
            limits.max_relationship_graph_nodes(),
            SourceLimitKind::RelationshipGraphNodes,
        )?;
        visited
            .try_reserve(1)
            .map_err(|source| allocation("OPC relationship graph", source))?;
        work_queue
            .try_reserve(1)
            .map_err(|source| allocation("OPC relationship work queue", source))?;
        // `to_string()` here would route the name through `Display`; the key is
        // exactly `PackURI::as_str`, so copy it directly.
        visited.insert(partname.as_str().to_owned(), SmallVec::new());
        work_queue.push(partname);
        Ok(())
    }

    /// Resolve the content type of a relationship part.
    ///
    /// ECMA-376 Part 2 §9.2 fixes the content type of every Relationships part,
    /// and §9.1.2 reserves the `_rels/*.rels` naming that identifies one, so a
    /// manifest that omits the mapping leaves nothing ambiguous. A manifest that
    /// maps a reserved relationship name onto some *other* type breaks a
    /// producer rule only: LibreOffice and Apache POI identify relationship
    /// parts purely by name, and the part is parsed as relationships either
    /// way. The fixed type is substituted and the declared one recorded.
    fn relationship_part_content_type(
        content_types: &ContentTypeMap,
        partname: &PackURI,
        report: &mut ToleranceReport,
    ) -> Result<String> {
        match content_types.get(partname) {
            Ok(declared) if declared == ct::OPC_RELATIONSHIPS => Ok(declared),
            Ok(declared) => {
                report.record(
                    ContentTypeDefect::RelationshipPartType,
                    CONTENT_TYPES_URI,
                    Some(partname.as_str()),
                    Some(&declared),
                );
                Ok(ct::OPC_RELATIONSHIPS.to_string())
            },
            Err(OpcError::ContentTypeNotFound(_)) => Ok(ct::OPC_RELATIONSHIPS.to_string()),
            Err(error) => Err(error),
        }
    }

    /// Return whether a ZIP member is an OPC relationship part rather than an
    /// ordinary package part. Relationship parts live in an `_rels` directory
    /// and have a `.rels` suffix.
    fn is_relationship_member(member_name: &str) -> bool {
        let Some((directory, filename)) = member_name.rsplit_once('/') else {
            return false;
        };
        let has_rels_extension = filename
            .rsplit_once('.')
            .is_some_and(|(_, extension)| extension.eq_ignore_ascii_case("rels"));
        has_rels_extension && (directory == "_rels" || directory.ends_with("/_rels"))
    }

    fn relationship_part_has_relationships(member_name: &str) -> bool {
        Self::is_relationship_member(member_name)
            && (member_name.starts_with("_rels/_rels/") || member_name.contains("/_rels/_rels/"))
    }

    /// Get an iterator over all serialized parts.
    pub fn iter_sparts(&self) -> impl Iterator<Item = &SerializedPart> {
        self.sparts.iter()
    }

    /// Get package-level relationships.
    #[must_use]
    pub fn pkg_srels(&self) -> &[SerializedRelationship] {
        &self.pkg_srels
    }

    /// Take ownership of package-level relationships (zero-copy move).
    pub fn take_pkg_srels(&mut self) -> SmallVec<[SerializedRelationship; 8]> {
        std::mem::take(&mut self.pkg_srels)
    }

    pub(crate) fn take_source_relationships(&mut self) -> HashMap<PackURI, Arc<Vec<u8>>> {
        std::mem::take(&mut self.source_relationships)
    }

    pub(crate) fn take_source_content_types(&mut self) -> (Arc<Vec<u8>>, ContentTypeMap) {
        (
            Arc::clone(&self.source_content_types_xml),
            std::mem::replace(&mut self.source_content_types, ContentTypeMap::empty()),
        )
    }

    /// Take ownership of all serialized parts (zero-copy move).
    pub fn take_sparts(&mut self) -> Vec<SerializedPart> {
        std::mem::take(&mut self.sparts)
    }

    /// ZIP items that were present in the archive but are not OPC parts.
    ///
    /// Their contents are never decompressed; the entries exist so that
    /// tolerating archive junk does not hide it from the caller.
    #[must_use]
    pub fn non_part_members(&self) -> &[NonPartMember] {
        &self.non_part_members
    }

    /// Take ownership of the reported non-part members (zero-copy move).
    pub fn take_non_part_members(&mut self) -> Vec<NonPartMember> {
        std::mem::take(&mut self.non_part_members)
    }

    /// Reference-compatible repairs applied while the package was admitted.
    ///
    /// See [`crate::leniency`]; a conformant package reports clean.
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance_report
    }

    /// Take ownership of the tolerance report (zero-copy move).
    pub fn take_tolerance_report(&mut self) -> ToleranceReport {
        std::mem::take(&mut self.tolerance_report)
    }
}

#[derive(Default)]
struct RelationshipLedger {
    source_xml: Option<HashMap<PackURI, Arc<Vec<u8>>>>,
    /// Reference-compatible repairs recorded while the package's manifests
    /// were admitted, in discovery order.
    report: ToleranceReport,
    relationship_xml_metrics: HashMap<PackURI, RelationshipXmlMetrics>,
    declared_xml_bytes: u64,
    retained_xml_bytes: u64,
    relationships: u64,
    xml_events: u64,
}

impl RelationshipLedger {
    fn retaining_source() -> Self {
        Self {
            source_xml: Some(HashMap::new()),
            ..Self::default()
        }
    }

    fn record_relationship_xml_metrics(
        &mut self,
        owner: &PackURI,
        metrics: RelationshipXmlMetrics,
        limits: SourceLimits,
    ) -> Result<()> {
        // A relationship owner can be encountered more than once while the
        // graph and typed-part catalog are assembled. Keep one scalar record
        // per owner and avoid charging duplicate map entries.
        if self.relationship_xml_metrics.contains_key(owner) {
            return Ok(());
        }
        checked_increment(
            self.relationship_xml_metrics.len(),
            limits.max_relationship_parts(),
            SourceLimitKind::RelationshipParts,
        )?;
        self.relationship_xml_metrics
            .try_reserve(1)
            .map_err(|source| allocation("OPC relationship XML metrics", source))?;
        self.relationship_xml_metrics.insert(owner.clone(), metrics);
        Ok(())
    }

    fn preflight_xml_bytes(&mut self, limits: SourceLimits, bytes: u64) -> Result<()> {
        limits.check(
            SourceLimitKind::RelationshipXmlBytes,
            bytes,
            limits.max_relationship_xml_bytes() as u64,
        )?;
        self.declared_xml_bytes = checked_add(
            self.declared_xml_bytes,
            bytes,
            SourceLimitKind::TotalRelationshipXmlBytes,
            limits.max_total_relationship_xml_bytes() as u64,
        )?;
        Ok(())
    }

    fn retain_xml_bytes(&mut self, limits: SourceLimits, bytes: u64) -> Result<()> {
        limits.check(
            SourceLimitKind::RelationshipXmlBytes,
            bytes,
            limits.max_relationship_xml_bytes() as u64,
        )?;
        self.retained_xml_bytes = checked_add(
            self.retained_xml_bytes,
            bytes,
            SourceLimitKind::TotalRelationshipXmlBytes,
            limits.max_total_relationship_xml_bytes() as u64,
        )?;
        Ok(())
    }

    fn add_relationship(&mut self, limits: SourceLimits) -> Result<()> {
        self.relationships = checked_add(
            self.relationships,
            1,
            SourceLimitKind::TotalRelationships,
            limits.max_total_relationships() as u64,
        )?;
        Ok(())
    }

    fn add_event(&mut self, limits: SourceLimits) -> Result<()> {
        self.xml_events = checked_add(
            self.xml_events,
            1,
            SourceLimitKind::TotalRelationshipXmlEvents,
            limits.max_total_relationship_xml_events() as u64,
        )?;
        Ok(())
    }
}

/// What [`inspect_relationship_element`] found.
enum InspectedRelationship {
    /// The `Relationships` document element.
    Root,
    /// A relationship appended to the catalog.
    Stored,
    /// A relationship skipped after a recorded defect, with its source ID.
    Discarded(String),
    /// An unknown element, recorded; its subtree must be skipped.
    Skipped,
}

#[allow(
    clippy::too_many_arguments,
    reason = "relationship element parsing threads the shared parse state; bundling it into a struct would not reduce complexity"
)]
fn inspect_relationship_element(
    relationships: &mut SmallVec<[SerializedRelationship; 8]>,
    ids: &mut HashSet<String>,
    resolved_namespace: &ResolveResult<'_>,
    element: &quick_xml::events::BytesStart<'_>,
    decoder: quick_xml::Decoder,
    base_uri: &str,
    source_uri: Option<&str>,
    depth: usize,
    root_seen: &mut bool,
    open_relationship: Option<&str>,
    limits: SourceLimits,
    ledger: &mut RelationshipLedger,
    report: &mut ToleranceReport,
) -> Result<InspectedRelationship> {
    let owner = source_uri.unwrap_or(base_uri);
    let correct_namespace = matches!(
        resolved_namespace,
        ResolveResult::Bound(Namespace(value))
            if *value == namespace::OPC_RELATIONSHIPS.as_bytes()
    );
    if depth == 0 {
        if *root_seen {
            return Err(OpcError::InvalidRelationshipsManifest(
                "multiple root elements".to_string(),
            ));
        }
        *root_seen = true;
        if element.local_name().as_ref() != b"Relationships" || !correct_namespace {
            return Err(OpcError::InvalidRelationshipsManifest(
                "root must be Relationships in the OPC relationships namespace".to_string(),
            ));
        }
        return Ok(InspectedRelationship::Root);
    }
    if let ResolveResult::Unknown(prefix) = resolved_namespace {
        // An unbound prefix breaks namespace well-formedness: still fatal.
        return Err(OpcError::InvalidRelationshipsManifest(format!(
            "unbound namespace prefix '{}' in relationships manifest",
            String::from_utf8_lossy(prefix)
        )));
    }
    if depth != 1 || element.local_name().as_ref() != b"Relationship" || !correct_namespace {
        // Annex C closes the content model as a producer rule. Apache POI
        // queries only `Relationship` elements; LibreOffice's SAX handler
        // throws. Skipping cannot invent a relationship, so the element and
        // its subtree are skipped and recorded.
        let name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
        report.record(
            RelationshipDefect::UnknownElement,
            owner,
            open_relationship,
            Some(bounded_name(&name)),
        );
        return Ok(InspectedRelationship::Skipped);
    }
    let next_relationship_count = checked_increment(
        relationships.len(),
        limits.max_relationships_per_part(),
        SourceLimitKind::RelationshipsPerPart,
    )?;

    let mut id_attribute = None;
    let mut type_attribute = None;
    let mut target_attribute = None;
    let mut target_mode_attribute = None;
    let mut unknown_attributes: SmallVec<[String; 2]> = SmallVec::new();
    for attribute_result in element.checked_attributes() {
        let attribute = attribute_result.map_err(|error| {
            OpcError::InvalidRelationshipsManifest(format!(
                "invalid Relationship attribute: {error}"
            ))
        })?;
        limits.check(
            SourceLimitKind::XmlAttributeBytes,
            attribute.value.as_ref().len() as u64,
            limits.max_xml_attribute_bytes() as u64,
        )?;
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
            .map_err(|error| {
                OpcError::InvalidRelationshipsManifest(format!(
                    "invalid Relationship attribute value: {error}"
                ))
            })?;
        limits.check(
            SourceLimitKind::XmlAttributeBytes,
            value.len() as u64,
            limits.max_xml_attribute_bytes() as u64,
        )?;
        match attribute.key.as_ref() {
            b"Id" => id_attribute = Some(value.into_owned()),
            b"Type" => type_attribute = Some(value),
            b"Target" => target_attribute = Some(value),
            b"TargetMode" => target_mode_attribute = Some(value),
            b"xmlns" => {},
            name if name.starts_with(b"xmlns:") => {},
            // Apache POI and LibreOffice both ignore attributes they do not
            // query; recorded once the Id is known.
            name => {
                unknown_attributes
                    .try_reserve(1)
                    .map_err(|_| OpcError::CollectionAllocation {
                        resource: "OPC unknown relationship attributes",
                    })?;
                unknown_attributes.push(String::from_utf8_lossy(name).into_owned());
            },
        }
    }
    let id = required_relationship_attribute(id_attribute, "Id")?;
    if let Some(target) = target_attribute.as_deref() {
        limits.check(
            SourceLimitKind::RelationshipTargetBytes,
            target.len() as u64,
            limits.max_relationship_target_bytes() as u64,
        )?;
    }
    admit_relationship_id(&id, owner, report)?;
    for name in &unknown_attributes {
        report.record(
            RelationshipDefect::UnknownAttribute,
            owner,
            Some(&id),
            Some(bounded_name(name)),
        );
    }
    // CT_Relationship marks Type and Target required, a schema rule with no
    // consumer directive: LibreOffice requires only Id, and Word keeps such a
    // relationship as a dead link. A relationship that names no type or no
    // target can reach nothing and be found by no consumer, so it is skipped
    // and recorded (still charged against the relationship budget). It never
    // claims its Id, so a later well-formed relationship may use it.
    let relationship_type = type_attribute.filter(|value| !value.is_empty());
    let target = target_attribute.filter(|value| !value.is_empty());
    let (relationship_type, target) = match (relationship_type, target) {
        (Some(relationship_type), Some(target)) => (relationship_type, target),
        (None, target) => {
            ledger.add_relationship(limits)?;
            report.record(
                RelationshipDefect::MissingType,
                owner,
                Some(&id),
                target.as_deref(),
            );
            return Ok(InspectedRelationship::Discarded(id));
        },
        (Some(relationship_type), None) => {
            ledger.add_relationship(limits)?;
            report.record(
                RelationshipDefect::MissingTarget,
                owner,
                Some(&id),
                Some(&relationship_type),
            );
            return Ok(InspectedRelationship::Discarded(id));
        },
    };
    // The small catalogs kept inline already own every accepted ID.
    // Build the lookup set only once the catalog grows beyond that bound.
    let duplicate = if relationships.len() < relationships.inline_size() {
        relationships.iter().any(|rel| rel.r_id == id)
    } else {
        if ids.is_empty() {
            ids.try_reserve(relationships.len())
                .map_err(|source| allocation("OPC relationship IDs", source))?;
            ids.extend(relationships.iter().map(|rel| rel.r_id.clone()));
        }
        ids.try_reserve(1)
            .map_err(|source| allocation("OPC relationship IDs", source))?;
        !ids.insert(id.clone())
    };
    if duplicate {
        // ECMA-376 Part 2 §6.5.3.4 makes Id uniqueness a producer rule with no
        // consumer directive. Keep the first relationship — LibreOffice
        // resolves by first match — and record the dropped duplicate. It is
        // still charged against the relationship budget it consumed.
        ledger.add_relationship(limits)?;
        report.record(
            RelationshipDefect::DuplicateId,
            owner,
            Some(&id),
            Some(&target),
        );
        return Ok(InspectedRelationship::Discarded(id));
    }
    let target_mode = match target_mode_attribute {
        None => TargetMode::Internal,
        Some(value) => {
            let (mode, repair) = TargetMode::parse_tolerant(&value);
            if let Some(defect) = repair {
                report.record(defect, owner, Some(&id), Some(&value));
            }
            mode
        },
    };
    if invalid_relationship_uri(&relationship_type, true)
        || invalid_relationship_uri(&target, false)
    {
        return Err(OpcError::InvalidRelationshipsManifest(
            "relationship Type or Target is not a valid URI reference".to_string(),
        ));
    }
    relationships
        .try_reserve(1)
        .map_err(|_| OpcError::CollectionAllocation {
            resource: "OPC relationships",
        })?;
    ledger.add_relationship(limits)?;
    debug_assert_eq!(next_relationship_count, relationships.len() + 1);
    relationships.push(SerializedRelationship {
        base_uri: base_uri.to_string(),
        source_uri: source_uri.map(str::to_string),
        r_id: id,
        reltype: relationship_type.into_owned(),
        target_ref: target.into_owned(),
        target_mode,
    });
    Ok(InspectedRelationship::Stored)
}

/// Both fields reject controls. Only the relationship type also rejects
/// whitespace. ASCII space is the only ASCII whitespace outside the controls.
fn invalid_relationship_uri(value: &str, reject_spaces: bool) -> bool {
    if value.is_ascii() {
        let first_allowed = if reject_spaces { b'!' } else { b' ' };
        value
            .bytes()
            .any(|byte| byte < first_allowed || byte == 0x7f)
    } else {
        value
            .chars()
            .any(|ch| ch.is_control() || (reject_spaces && ch.is_whitespace()))
    }
}

#[test]
fn relationship_uri_character_checks_match_unicode_rules() {
    for ch in (char::from(0)..=char::from(127)).chain(['é', '\u{85}', '\u{a0}', '\u{2028}']) {
        let value = format!("urn:example{ch}tail");
        assert_eq!(invalid_relationship_uri(&value, false), ch.is_control());
        assert_eq!(
            invalid_relationship_uri(&value, true),
            ch.is_control() || ch.is_whitespace()
        );
    }
}

fn required_relationship_attribute(value: Option<String>, name: &str) -> Result<String> {
    value.filter(|text| !text.is_empty()).ok_or_else(|| {
        OpcError::InvalidRelationshipsManifest(format!(
            "Relationship requires a non-empty {name} attribute"
        ))
    })
}

/// Admit a source relationship `Id`.
///
/// ST_RelationshipId is `xsd:ID`, but `r:id` references resolve it by string
/// equality: LibreOffice and Apache POI both keep it as an opaque string. A
/// non-empty `Id` that is not an XML ID is therefore kept verbatim and
/// recorded. An `Id` carrying control characters (which cannot be written
/// back as XML 1.0) stays a hard error; the caller has already rejected an
/// empty one.
pub(crate) fn admit_relationship_id(
    id: &str,
    owner: &str,
    report: &mut ToleranceReport,
) -> Result<()> {
    if is_xml_id(id) {
        return Ok(());
    }
    if !admissible_source_relationship_id(id) {
        return Err(OpcError::InvalidRelationshipsManifest(format!(
            "relationship Id {id:?} is empty or contains control characters"
        )));
    }
    report.record(RelationshipDefect::NonConformingId, owner, Some(id), None);
    Ok(())
}

/// Whether a relationship `Id` read from a source manifest is admissible:
/// non-empty and free of control characters. An admissible `Id` need not be
/// an XML ID; authored ones must be.
pub(crate) fn admissible_source_relationship_id(id: &str) -> bool {
    !id.is_empty() && !id.chars().any(char::is_control)
}

pub(crate) fn is_xml_id(value: &str) -> bool {
    let mut characters = value.chars();
    characters.next().is_some_and(is_ncname_start) && characters.all(is_ncname_char)
}

fn is_ncname_start(character: char) -> bool {
    matches!(
        character,
        'A'..='Z'
            | '_'
            | 'a'..='z'
            | '\u{00c0}'..='\u{00d6}'
            | '\u{00d8}'..='\u{00f6}'
            | '\u{00f8}'..='\u{02ff}'
            | '\u{0370}'..='\u{037d}'
            | '\u{037f}'..='\u{1fff}'
            | '\u{200c}'..='\u{200d}'
            | '\u{2070}'..='\u{218f}'
            | '\u{2c00}'..='\u{2fef}'
            | '\u{3001}'..='\u{d7ff}'
            | '\u{f900}'..='\u{fdcf}'
            | '\u{fdf0}'..='\u{fffd}'
            | '\u{10000}'..='\u{effff}'
    )
}

fn is_ncname_char(character: char) -> bool {
    is_ncname_start(character)
        || matches!(
            character,
            '-' | '.' | '0'..='9' | '\u{00b7}' | '\u{0300}'..='\u{036f}' | '\u{203f}'..='\u{2040}'
        )
}

fn is_core_properties_relationship(relationship_type: &str) -> bool {
    matches!(
        relationship_type,
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
            | "http://purl.oclc.org/ooxml/package/relationships/metadata/core-properties"
    )
}

fn allocation(resource: &'static str, source: TryReserveError) -> OpcError {
    OpcError::Allocation { resource, source }
}

/// Whether a ZIP error reports a missing member rather than a damaged one.
fn is_member_missing(error: &soapberry_zip::Error) -> bool {
    matches!(error.kind(), soapberry_zip::ErrorKind::FileNotFound(_))
}

fn checked_increment(current: usize, maximum: usize, resource: SourceLimitKind) -> Result<usize> {
    let actual = current.checked_add(1).ok_or(OpcError::Limit {
        kind: resource,
        observed: u64::MAX,
        maximum: maximum as u64,
    })?;
    if actual > maximum {
        return Err(OpcError::Limit {
            kind: resource,
            observed: actual as u64,
            maximum: maximum as u64,
        });
    }
    Ok(actual)
}

fn checked_add(
    current: u64,
    additional: u64,
    resource: SourceLimitKind,
    maximum: u64,
) -> Result<u64> {
    let actual = current.checked_add(additional).ok_or(OpcError::Limit {
        kind: resource,
        observed: u64::MAX,
        maximum,
    })?;
    if actual > maximum {
        return Err(OpcError::Limit {
            kind: resource,
            observed: actual,
            maximum,
        });
    }
    Ok(actual)
}

/// Sum the unique relationship-member metrics retained by the admission
/// ledger.  A relationship owner can be visited more than once while the
/// graph and part catalog are assembled; the ledger's running parser counters
/// include those visits, while source-backed topology accounting represents
/// each physical `.rels` member exactly once.
fn relationship_xml_totals(
    metrics: &HashMap<PackURI, RelationshipXmlMetrics>,
    limits: SourceLimits,
) -> Result<(u64, u64)> {
    let mut bytes = 0_u64;
    let mut events = 0_u64;
    for metric in metrics.values() {
        bytes = checked_add(
            bytes,
            metric.uncompressed_bytes,
            SourceLimitKind::TotalRelationshipXmlBytes,
            limits.max_total_relationship_xml_bytes() as u64,
        )?;
        events = checked_add(
            events,
            metric.event_count,
            SourceLimitKind::TotalRelationshipXmlEvents,
            limits.max_total_relationship_xml_events() as u64,
        )?;
    }
    Ok((bytes, events))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::cell::Cell;
    use std::io::{self, Cursor, Read, Seek, SeekFrom};
    use std::sync::Arc;

    fn package_bytes(root_relationships: &[u8], document: &[u8]) -> Vec<u8> {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored(
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            )
            .unwrap();
        writer
            .write_stored("_rels/.rels", root_relationships)
            .unwrap();
        writer.write_stored("word/document.xml", document).unwrap();
        writer.finish_to_bytes().unwrap()
    }

    #[derive(Debug)]
    struct OverreportingSeekReader {
        inner: Cursor<Vec<u8>>,
    }

    impl Read for OverreportingSeekReader {
        fn read(&mut self, buffer: &mut [u8]) -> io::Result<usize> {
            Ok(buffer.len().saturating_add(1))
        }
    }

    impl Seek for OverreportingSeekReader {
        fn seek(&mut self, position: SeekFrom) -> io::Result<u64> {
            self.inner.seek(position)
        }
    }

    #[test]
    fn public_reader_probe_rejects_overreported_reads_without_panicking() {
        let bytes = package_bytes(
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
            b"document",
        );
        let mut reader = OverreportingSeekReader {
            inner: Cursor::new(bytes),
        };
        reader.seek(SeekFrom::Start(3)).unwrap();
        let original_position = reader.stream_position().unwrap();
        let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            probe_package_catalog_from_reader(&mut reader, SourceLimits::default())
        }))
        .expect("public OPC probe must not panic on a hostile reader");
        let error = result.unwrap_err();
        match error {
            OpcError::IoError(error) => {
                assert_eq!(error.kind(), io::ErrorKind::InvalidData);
                assert!(error.to_string().contains("OPC source reader returned"));
            },
            other => panic!("expected typed hostile-reader error, got {other:?}"),
        }
        assert_eq!(reader.stream_position().unwrap(), original_position);
    }

    #[test]
    fn structural_member_reuses_lazy_shared_decompression_allocation() {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_deflated("payload.xml", b"shared structural payload")
            .unwrap();
        let bytes = writer.finish_to_bytes().unwrap();
        let archive = soapberry_zip::office::LazyArchiveReader::new(
            &bytes,
            soapberry_zip::office::ArchiveLimits::default(),
            soapberry_zip::office::LazyArchiveCacheLimits::default(),
        )
        .unwrap();

        let member = read_structural_member(&archive, "payload.xml").unwrap();
        let cached = archive.read_shared("payload.xml").unwrap();
        match member {
            StructuralMember::Shared(shared) => {
                assert!(Arc::ptr_eq(&shared, &cached));
                assert_eq!(shared.as_slice(), b"shared structural payload");
            },
            StructuralMember::Borrowed(_) => {
                panic!("deflated structural member unexpectedly borrowed")
            },
            StructuralMember::Owned(_) => {
                panic!("lazy structural member did not use shared decompression")
            },
        }
    }

    #[test]
    fn structural_member_keeps_stored_payload_borrowed() {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored("payload.xml", b"borrowed structural payload")
            .unwrap();
        let bytes = writer.finish_to_bytes().unwrap();
        let archive = soapberry_zip::office::LazyArchiveReader::new(
            &bytes,
            soapberry_zip::office::ArchiveLimits::default(),
            soapberry_zip::office::LazyArchiveCacheLimits::default(),
        )
        .unwrap();
        let source = archive
            .read_stored_borrowed("payload.xml")
            .unwrap()
            .expect("stored payload must be borrowable");

        let member = read_structural_member(&archive, "payload.xml").unwrap();
        match member {
            StructuralMember::Borrowed(borrowed) => {
                assert_eq!(borrowed, b"borrowed structural payload");
                assert_eq!(borrowed.as_ptr(), source.as_ptr());
                assert_eq!(borrowed.len(), source.len());
                assert_eq!(archive.cache_size(), 0);
            },
            StructuralMember::Shared(_) => {
                panic!("stored structural member unexpectedly entered shared cache")
            },
            StructuralMember::Owned(_) => {
                panic!("stored structural member unexpectedly materialized")
            },
        }
    }

    #[test]
    fn structural_member_uses_owned_fallback_for_indexed_archive() {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored("payload.xml", b"indexed structural payload")
            .unwrap();
        let bytes = writer.finish_to_bytes().unwrap();
        let archive = soapberry_zip::office::IndexedArchive::from_reader(
            Cursor::new(bytes.clone()),
            bytes.len() as u64,
            soapberry_zip::office::ArchiveLimits::default(),
        )
        .unwrap();

        let member = read_structural_member(&archive, "payload.xml").unwrap();
        match member {
            StructuralMember::Owned(owned) => {
                assert_eq!(owned, b"indexed structural payload");
            },
            StructuralMember::Borrowed(_) => {
                panic!("indexed structural member unexpectedly borrowed")
            },
            StructuralMember::Shared(_) => {
                panic!("indexed structural member unexpectedly shared")
            },
        }
    }

    #[test]
    fn test_content_type_map() {
        let xml = br#"<?xml version="1.0"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                <Default Extension="xml" ContentType="application/xml"/>
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
            </Types>"#;

        let ct_map = ContentTypeMap::from_xml(xml, SourceLimits::default()).unwrap();

        let uri = PackURI::new("/test.xml").unwrap();
        assert_eq!(ct_map.get(&uri).unwrap(), "application/xml");

        let document_uri = PackURI::new("/word/document.xml").unwrap();
        assert_eq!(
            ct_map.get(&document_uri).unwrap(),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
        );
    }

    #[test]
    fn missing_relationship_parts_are_optional_but_malformed_xml_is_not() {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer.write_stored("placeholder", b"x").unwrap();
        let bytes = writer.finish_to_bytes().unwrap();
        let archive = soapberry_zip::office::LazyArchiveReader::new(
            &bytes,
            soapberry_zip::office::ArchiveLimits::default(),
            soapberry_zip::office::LazyArchiveCacheLimits::default(),
        )
        .unwrap();
        let package_uri = PackURI::new(PACKAGE_URI).unwrap();
        assert!(
            PackageReader::load_rels_lazy(
                &archive,
                &package_uri,
                SourceLimits::default(),
                &mut RelationshipLedger::default(),
            )
            .unwrap()
            .is_empty()
        );

        let malformed_bytes = package_bytes(
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:test" Target="document""#,
            b"document",
        );
        let malformed_archive = soapberry_zip::office::LazyArchiveReader::new(
            &malformed_bytes,
            soapberry_zip::office::ArchiveLimits::default(),
            soapberry_zip::office::LazyArchiveCacheLimits::default(),
        )
        .unwrap();
        let error = PackageReader::load_rels_lazy(
            &malformed_archive,
            &package_uri,
            SourceLimits::default(),
            &mut RelationshipLedger::default(),
        )
        .unwrap_err();
        assert!(matches!(error, OpcError::QuickXmlError(_)));
    }

    #[test]
    fn corrupt_required_parts_report_zip_errors() {
        const DOCUMENT: &[u8] = b"unique required document payload";
        let relationships = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="officeDocument" Target="word/document.xml"/></Relationships>"#;
        let mut bytes = package_bytes(relationships, DOCUMENT);
        let position = bytes
            .windows(DOCUMENT.len())
            .position(|window| window == DOCUMENT)
            .unwrap();
        bytes[position] ^= 0xff;

        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let Err(error) = PackageReader::from_phys_reader(&physical) else {
            panic!("corrupt required part unexpectedly loaded")
        };
        assert!(matches!(error, OpcError::ZipError(_)));
    }

    #[test]
    fn invalid_internal_relationship_targets_stay_dangling_and_are_recorded() {
        // An unresolvable internal target is not followed.
        let relationships = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="officeDocument" Target="../escape.xml"/></Relationships>"#;
        let bytes = package_bytes(relationships, b"document");
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let reader = PackageReader::from_phys_reader(&physical).unwrap();
        assert_eq!(reader.pkg_srels().len(), 1);
        let recorded = reader.tolerance_report().defects();
        assert_eq!(recorded.len(), 1);
        assert_eq!(
            recorded[0].defect(),
            crate::leniency::Defect::Relationship(RelationshipDefect::UnresolvableTarget)
        );
        assert_eq!(recorded[0].part(), "/");
        assert_eq!(recorded[0].item(), Some("rId1"));
        assert_eq!(recorded[0].value(), Some("../escape.xml"));
    }

    fn package_with_physical_parts(first: &str, second: &str) -> Vec<u8> {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored(
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="gif" ContentType="image/gif"/></Types>"#,
            )
            .unwrap();
        writer.write_stored(first, b"first").unwrap();
        writer.write_stored(second, b"second").unwrap();
        writer.finish_to_bytes().unwrap()
    }

    fn package_with_mixed_physical_parts() -> Vec<u8> {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored(
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            )
            .unwrap();
        writer
            .write_stored("stored/second.xml", b"stored second")
            .unwrap();
        writer
            .write_deflated("deflated/first.xml", b"deflated first")
            .unwrap();
        writer.finish_to_bytes().unwrap()
    }

    fn package_with_corrupt_deflate_and_later_malformed_relationship() -> Vec<u8> {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored(
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            )
            .unwrap();
        writer
            .write_deflated("bad.xml", b"corrupt Deflate payload")
            .unwrap();
        writer.write_stored("later.xml", b"later payload").unwrap();
        writer
            .write_stored(
                "_rels/later.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:test" Target="later.xml""#,
            )
            .unwrap();
        writer.finish_to_bytes().unwrap()
    }

    fn corrupt_local_member_payload(bytes: &mut [u8], wanted_name: &[u8]) {
        const LOCAL_HEADER: [u8; 4] = 0x0403_4b50_u32.to_le_bytes();
        let local_offset = bytes
            .windows(4)
            .enumerate()
            .find_map(|(offset, signature)| {
                if signature != LOCAL_HEADER || offset.saturating_add(30) > bytes.len() {
                    return None;
                }
                let name_len =
                    u16::from_le_bytes([bytes[offset + 26], bytes[offset + 27]]) as usize;
                let name_end = offset.saturating_add(30).saturating_add(name_len);
                (name_end <= bytes.len() && &bytes[offset + 30..name_end] == wanted_name)
                    .then_some(offset)
            })
            .expect("local member header");
        let name_len = usize::from(u16::from_le_bytes(
            bytes[local_offset + 26..local_offset + 28]
                .try_into()
                .unwrap(),
        ));
        let extra_len = usize::from(u16::from_le_bytes(
            bytes[local_offset + 28..local_offset + 30]
                .try_into()
                .unwrap(),
        ));
        bytes[local_offset + 30 + name_len + extra_len] ^= 0xff;
    }

    #[test]
    fn eager_serialized_parts_follow_physical_order_and_reuse_archive_payloads() {
        let bytes = package_with_physical_parts("z/second.xml", "a/first.xml");
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let reader = PackageReader::from_phys_reader(&physical).unwrap();

        let names = reader
            .iter_sparts()
            .map(|spart| spart.partname.as_str())
            .collect::<Vec<_>>();
        assert_eq!(names, ["/z/second.xml", "/a/first.xml"]);

        for spart in reader.iter_sparts() {
            let archive_blob = physical
                .archive()
                .read_shared(spart.partname.membername())
                .unwrap();
            assert!(Arc::ptr_eq(
                &archive_blob,
                spart
                    .payload()
                    .decoded()
                    .expect("an eager read materializes every payload")
            ));
        }
    }

    #[test]
    fn eager_serialized_parts_preserve_mixed_storage_and_shared_identity() {
        let bytes = package_with_mixed_physical_parts();
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let reader = PackageReader::from_phys_reader(&physical).unwrap();

        let names = reader
            .iter_sparts()
            .map(|spart| spart.partname.as_str())
            .collect::<Vec<_>>();
        assert_eq!(names, ["/stored/second.xml", "/deflated/first.xml"]);

        for spart in reader.iter_sparts() {
            let archive_blob = physical
                .archive()
                .read_shared(spart.partname.membername())
                .unwrap();
            assert!(Arc::ptr_eq(
                &archive_blob,
                spart
                    .payload()
                    .decoded()
                    .expect("an eager read materializes every payload")
            ));
        }
        assert_eq!(
            physical
                .archive()
                .read_shared("deflated/first.xml")
                .unwrap()
                .as_slice(),
            b"deflated first"
        );
    }

    #[test]
    fn serial_eager_payload_error_precedes_later_relationship_error_and_preflight() {
        let mut corrupt_bytes = package_with_corrupt_deflate_and_later_malformed_relationship();
        corrupt_local_member_payload(&mut corrupt_bytes, b"bad.xml");
        let physical = PhysPkgReader::new(&corrupt_bytes, SourceLimits::default()).unwrap();
        let Err(payload_error) = PackageReader::from_phys_reader(&physical) else {
            panic!("corrupt eager payload unexpectedly loaded")
        };
        assert!(matches!(
            &payload_error,
            OpcError::IoError(error)
                if error.kind() == io::ErrorKind::InvalidInput
                    && error.to_string().contains("corrupt deflate")
        ));

        let bytes = package_with_corrupt_deflate_and_later_malformed_relationship();
        let limits = SourceLimits::builder()
            .max_part_bytes(1)
            .unwrap()
            .build()
            .unwrap();
        let limited_physical = PhysPkgReader::new(&bytes, limits).unwrap();
        let Err(preflight_error) = PackageReader::from_phys_reader(&limited_physical) else {
            panic!("declared eager payload limit unexpectedly accepted")
        };
        assert!(matches!(
            preflight_error,
            OpcError::Limit {
                kind: SourceLimitKind::PartBytes,
                ..
            }
        ));
    }

    #[test]
    fn eager_declared_part_preflight_rejects_before_bulk_reader_invocation() {
        let bytes = package_with_physical_parts("z/second.xml", "a/first.xml");
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let archive = physical.archive();
        let content_types_member = PackageReader::locate_content_types_member(archive).unwrap();
        let content_types_xml = read_structural_member(archive, content_types_member).unwrap();
        let content_types =
            ContentTypeMap::from_xml(content_types_xml.as_bytes(), SourceLimits::default())
                .unwrap();
        let package_uri = PackURI::new(PACKAGE_URI).unwrap();
        let mut ledger = RelationshipLedger::default();
        let pkg_srels = PackageReader::load_rels_lazy(
            archive,
            &package_uri,
            SourceLimits::default(),
            &mut ledger,
        )
        .unwrap();
        let mut non_part_members = Vec::new();
        let limits = SourceLimits::builder()
            .max_part_bytes(4)
            .unwrap()
            .build()
            .unwrap();
        let called = Cell::new(false);

        let error = PackageReader::load_parts_eager(
            archive,
            content_types_member,
            &pkg_srels,
            &content_types,
            &mut non_part_members,
            limits,
            &mut ledger,
            |_names| {
                called.set(true);
                Err(OpcError::ZipError(
                    "eager bulk reader was called after preflight failure".to_string(),
                ))
            },
        )
        .unwrap_err();

        assert!(!called.get());
        assert!(matches!(
            error,
            OpcError::Limit {
                kind: SourceLimitKind::PartBytes,
                ..
            }
        ));
    }

    #[test]
    fn rejects_equivalent_and_derived_physical_part_names() {
        let bytes = package_with_physical_parts("word/document.xml", "WORD/DOCUMENT.XML");
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let Err(error) = PackageReader::from_phys_reader(&physical) else {
            panic!("case-equivalent part names unexpectedly loaded")
        };
        assert!(matches!(error, OpcError::EquivalentPartNames { .. }));

        let derived_bytes =
            package_with_physical_parts("word/document.xml", "word/document.xml/image.gif");
        let derived_physical = PhysPkgReader::new(&derived_bytes, SourceLimits::default()).unwrap();
        let Err(derived_error) = PackageReader::from_phys_reader(&derived_physical) else {
            panic!("derived part names unexpectedly loaded")
        };
        assert!(matches!(derived_error, OpcError::DerivedPartNames { .. }));
    }

    #[test]
    fn rejects_apache_poi_derived_part_name_fixture() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/openxml4j/OPCCompliance_DerivedPartNameFAIL.docx");
        let bytes = std::fs::read(path).unwrap();
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let Err(error) = PackageReader::from_phys_reader(&physical) else {
            panic!("Apache POI derived-name failure fixture unexpectedly loaded")
        };
        assert!(matches!(error, OpcError::DerivedPartNames { .. }));
    }

    fn relationships_xml(children: &str) -> String {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{children}</Relationships>"#
        )
    }

    #[test]
    fn duplicate_relationship_ids_keep_the_first_target_across_inline_storage() {
        let mut children = String::new();
        for i in 0..12 {
            let id = format!("rId{i}");
            children.push_str(&relationship(&id, "urn:original", "first.xml"));
            children.push_str(&relationship(&id, "urn:duplicate", "dropped.xml"));
        }
        children.push_str(&relationship("rId0", "urn:duplicate", "dropped.xml"));
        let xml = relationships_xml(&children);
        let parsed = PackageReader::parse_rels_xml(xml.as_bytes(), "/word").unwrap();
        assert_eq!(parsed.len(), 12);
        assert!(parsed.iter().all(|rel| rel.target_ref == "first.xml"));
    }

    #[test]
    fn relationships_manifest_requires_schema_root_and_direct_children() {
        for xml in [
            "<Relationships/>",
            r#"<Relationships xmlns="urn:wrong"/>"#,
            r#"<Wrong xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
            &relationships_xml("<x:Unbound/>"),
            &format!(
                "<!DOCTYPE Relationships>{}",
                relationships_xml(r#"<Relationship Id="rId1" Type="urn:test" Target="part.xml"/>"#)
            ),
        ] {
            assert!(matches!(
                PackageReader::parse_rels_xml(xml.as_bytes(), "/word"),
                Err(OpcError::InvalidRelationshipsManifest(_))
            ));
        }
    }

    /// Unknown elements (with their subtrees), unknown
    /// attributes, character data, and CDATA are ignored and recorded.
    #[test]
    fn relationships_manifest_shape_deviations_are_ignored_and_recorded() {
        let xml = format!(
            r#"<Relationships xmlns="{}" xmlns:x="urn:vendor">text<x:Wrapper><Relationship Id="rId9" Type="urn:hidden" Target="hidden.xml"/></x:Wrapper><Relationship Id="rId1" Type="urn:test" Target="part.xml" x:hint="1" Extra="y"><x:note>inner</x:note><![CDATA[data]]></Relationship><Relationship Id="rId2" Type="urn:test" Target="other.xml">plain</Relationship></Relationships>"#,
            namespace::OPC_RELATIONSHIPS
        );
        let limits = SourceLimits::default();
        let mut ledger = RelationshipLedger::default();
        let mut report = ToleranceReport::default();
        let relationships = PackageReader::parse_rels_xml_with_source(
            xml.as_bytes(),
            "/word",
            Some("/word/document.xml"),
            limits,
            &mut ledger,
            &mut report,
        )
        .unwrap();
        assert_eq!(
            relationships
                .iter()
                .map(|relationship| relationship.r_id.as_str())
                .collect::<Vec<_>>(),
            ["rId1", "rId2"]
        );
        let recorded = report
            .iter()
            .map(|tolerated| {
                assert_eq!(tolerated.part(), "/word/document.xml");
                (tolerated.defect(), tolerated.item(), tolerated.value())
            })
            .collect::<Vec<_>>();
        let defect = |defect: RelationshipDefect| crate::leniency::Defect::from(defect);
        assert_eq!(
            recorded,
            vec![
                (
                    defect(RelationshipDefect::UnexpectedContent),
                    None,
                    Some(TEXT_NODE)
                ),
                (
                    defect(RelationshipDefect::UnknownElement),
                    None,
                    Some("x:Wrapper")
                ),
                (
                    defect(RelationshipDefect::UnknownAttribute),
                    Some("rId1"),
                    Some("x:hint")
                ),
                (
                    defect(RelationshipDefect::UnknownAttribute),
                    Some("rId1"),
                    Some("Extra")
                ),
                (
                    defect(RelationshipDefect::UnknownElement),
                    Some("rId1"),
                    Some("x:note")
                ),
                (
                    defect(RelationshipDefect::UnexpectedContent),
                    Some("rId1"),
                    Some(CDATA_NODE)
                ),
                (
                    defect(RelationshipDefect::UnexpectedContent),
                    Some("rId2"),
                    Some(TEXT_NODE)
                ),
            ]
        );

        // A conformant manifest records nothing.
        let mut clean = ToleranceReport::default();
        PackageReader::parse_rels_xml_with_source(
            relationships_xml(r#"<Relationship Id="rId1" Type="urn:test" Target="part.xml"/>"#)
                .as_bytes(),
            "/word",
            None,
            limits,
            &mut RelationshipLedger::default(),
            &mut clean,
        )
        .unwrap();
        assert!(clean.is_clean());
    }

    #[test]
    fn relationship_metrics_follow_trimmed_ingress_event_policy() {
        // The source catalog parser intentionally trims whitespace-only text
        // between markup.  Keep a noncanonical prefix, indentation, and an
        // opaque comment here so the metric proves that it is the ingress
        // parser's event ledger rather than a later raw-byte scan.  The six
        // admitted events are Decl, Start, Empty, Comment, End, and Eof.
        let xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<r:Relationships xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships">
    <!-- retained source metadata -->
    <r:Relationship Id="rId1" Type="urn:test:type" Target="document.xml" />
</r:Relationships>
"#;
        let limits = SourceLimits::default();
        let mut ledger = RelationshipLedger::default();
        ledger
            .preflight_xml_bytes(limits, xml.len() as u64)
            .unwrap();
        ledger.retain_xml_bytes(limits, xml.len() as u64).unwrap();
        let event_start = ledger.xml_events;
        let relationships = PackageReader::parse_rels_xml_with_source(
            xml,
            "/",
            Some("/"),
            limits,
            &mut ledger,
            &mut ToleranceReport::default(),
        )
        .unwrap();
        let event_count = ledger.xml_events.checked_sub(event_start).unwrap();
        ledger
            .record_relationship_xml_metrics(
                &PackURI::new("/").unwrap(),
                RelationshipXmlMetrics {
                    uncompressed_bytes: xml.len() as u64,
                    event_count,
                    relationship_count: relationships.len() as u64,
                },
                limits,
            )
            .unwrap();

        assert_eq!(relationships.len(), 1);
        assert_eq!(event_count, 6);
        assert_eq!(ledger.xml_events, event_count);
        assert_eq!(ledger.relationships, 1);
        assert_eq!(
            ledger
                .relationship_xml_metrics
                .get(&PackURI::new("/").unwrap()),
            Some(&RelationshipXmlMetrics {
                uncompressed_bytes: xml.len() as u64,
                event_count: 6,
                relationship_count: 1,
            })
        );
        // Metrics retain scalar facts only.  No relationship XML cache is
        // created by the deferred/source-catalog ledger.
        assert!(ledger.source_xml.is_none());
    }

    #[test]
    fn relationships_require_ids_and_repair_cataloged_defects() {
        for child in [
            r#"<Relationship Type="urn:test" Target="part.xml"/>"#,
            r#"<Relationship Id="" Type="urn:test" Target="part.xml"/>"#,
            r#"<Relationship Id="a&#1;" Type="urn:test" Target="part.xml"/>"#,
        ] {
            let xml = relationships_xml(child);
            assert!(PackageReader::parse_rels_xml(xml.as_bytes(), "/word").is_err());
        }

        // A non-empty Id that is not an XML ID is kept
        // verbatim and recorded.
        for id in ["1bad", "r:id", "1"] {
            let xml = relationships_xml(&format!(
                r#"<Relationship Id="{id}" Type="urn:test" Target="part.xml"/>"#
            ));
            let mut report = ToleranceReport::default();
            let mut ledger = RelationshipLedger::default();
            let parsed = PackageReader::parse_rels_xml_with_source(
                xml.as_bytes(),
                "/word",
                Some("/word/document.xml"),
                SourceLimits::default(),
                &mut ledger,
                &mut report,
            )
            .unwrap();
            assert_eq!(parsed[0].r_id, id);
            let recorded = &report.defects()[0];
            assert_eq!(
                recorded.defect(),
                RelationshipDefect::NonConformingId.into(),
                "{id}"
            );
            assert_eq!(recorded.part(), "/word/document.xml");
            assert_eq!(recorded.item(), Some(id));
        }

        // A relationship without Type or Target is skipped.
        for child in [
            r#"<Relationship Id="rId1" Target="part.xml"/>"#,
            r#"<Relationship Id="rId1" Type="urn:test"/>"#,
            r#"<Relationship Id="rId1" Type="" Target="part.xml"/>"#,
            r#"<Relationship Id="rId1" Type="urn:test" Target=""/>"#,
        ] {
            let xml = relationships_xml(child);
            let parsed = PackageReader::parse_rels_xml(xml.as_bytes(), "/word").unwrap();
            assert!(parsed.is_empty(), "{child}");
        }

        // TargetMode is read case-insensitively, and an
        // unrecognized value is read as External.
        for (mode, expected) in [
            ("external", TargetMode::External),
            ("INTERNAL", TargetMode::Internal),
            ("bogus", TargetMode::External),
        ] {
            let xml = relationships_xml(&format!(
                r#"<Relationship Id="rId1" Type="urn:test" Target="part.xml" TargetMode="{mode}"/>"#
            ));
            let parsed = PackageReader::parse_rels_xml(xml.as_bytes(), "/word").unwrap();
            assert_eq!(parsed[0].target_mode, expected, "{mode}");
        }

        // A duplicated Id keeps the first relationship.
        let duplicate = relationships_xml(
            r#"<Relationship Id="rId1" Type="urn:a" Target="a.xml"/><Relationship Id="rId1" Type="urn:b" Target="b.xml"/>"#,
        );
        let parsed = PackageReader::parse_rels_xml(duplicate.as_bytes(), "/word").unwrap();
        assert_eq!(parsed.len(), 1);
        assert_eq!(parsed[0].reltype, "urn:a");
    }

    fn read_with_limits(bytes: &[u8], limits: SourceLimits) -> Result<PackageReader> {
        let physical = PhysPkgReader::new(bytes, limits)?;
        PackageReader::from_phys_reader(&physical)
    }

    fn relationship(id: &str, relationship_type: &str, target: &str) -> String {
        format!(r#"<Relationship Id="{id}" Type="{relationship_type}" Target="{target}"/>"#)
    }

    fn package_with_extra_parts(
        root_relationships: &[u8],
        parts: &[(&str, &[u8])],
        document_relationships: Option<&[u8]>,
    ) -> Vec<u8> {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_stored(
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            )
            .unwrap();
        writer
            .write_stored("_rels/.rels", root_relationships)
            .unwrap();
        for (name, data) in parts {
            writer.write_stored(name, data).unwrap();
        }
        if let Some(rels) = document_relationships {
            writer
                .write_stored("word/_rels/document.xml.rels", rels)
                .unwrap();
        }
        writer.finish_to_bytes().unwrap()
    }

    fn assert_limit(bytes: &[u8], limits: SourceLimits, resource: SourceLimitKind) {
        match read_with_limits(bytes, limits) {
            Err(OpcError::Limit { kind: actual, .. }) if actual == resource => {},
            Err(error) => panic!("expected {resource} limit, got {error:?}"),
            Ok(_) => panic!("expected {resource} limit, package was accepted"),
        }
    }

    #[test]
    fn read_limits_bound_physical_and_retained_parts_before_parallel_loading() {
        let root = relationships_xml(&relationship("rId1", "urn:test", "word/document.xml"));
        let exact =
            package_with_extra_parts(root.as_bytes(), &[("word/document.xml", b"ok")], None);
        assert!(
            read_with_limits(
                &exact,
                SourceLimits::builder()
                    .max_members(3)
                    .unwrap()
                    .max_relationship_parts(1)
                    .unwrap()
                    .max_parts(1)
                    .unwrap()
                    .max_part_bytes(2)
                    .unwrap()
                    .max_total_part_bytes(2)
                    .unwrap()
                    .build()
                    .unwrap(),
            )
            .is_ok()
        );

        assert_limit(
            &exact,
            SourceLimits::builder()
                .max_members(2)
                .unwrap()
                .max_relationship_parts(1)
                .unwrap()
                .max_parts(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::Members,
        );
        assert_limit(
            &package_with_extra_parts(
                root.as_bytes(),
                &[("word/document.xml", b"ok"), ("word/extra.xml", b"ok")],
                None,
            ),
            SourceLimits::builder()
                .max_parts(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::Parts,
        );
        assert_limit(
            &exact,
            SourceLimits::builder()
                .max_part_bytes(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::PartBytes,
        );
        assert_limit(
            &package_with_extra_parts(
                root.as_bytes(),
                &[("word/document.xml", b"ok"), ("word/extra.xml", b"ok")],
                None,
            ),
            SourceLimits::builder()
                .max_total_part_bytes(3)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::TotalPartBytes,
        );
    }

    #[test]
    fn read_limits_bound_relationship_resources_at_exact_boundaries() {
        const RELATIONSHIPS_CONTENT_TYPE: &str =
            "application/vnd.openxmlformats-package.relationships+xml";
        let internal = relationship("rId1", "urn:x", "word/document.xml");
        let root = relationships_xml(&internal);
        let exact = package_with_extra_parts(root.as_bytes(), &[("word/document.xml", b"x")], None);
        let exact_limits = SourceLimits::builder()
            .max_relationship_parts(1)
            .unwrap()
            .max_relationship_xml_bytes(root.len())
            .unwrap()
            .max_total_relationship_xml_bytes(root.len())
            .unwrap()
            .max_relationships_per_part(1)
            .unwrap()
            .max_total_relationships(1)
            .unwrap()
            .max_relationship_graph_nodes(1)
            .unwrap()
            .max_events(5)
            .unwrap()
            .max_total_relationship_xml_events(4)
            .unwrap()
            .max_depth(1)
            .unwrap()
            .max_xml_attribute_bytes(RELATIONSHIPS_CONTENT_TYPE.len())
            .unwrap()
            .max_relationship_target_bytes("/word/document.xml".len())
            .unwrap()
            .build()
            .unwrap();
        assert!(read_with_limits(&exact, exact_limits).is_ok());

        let child = relationships_xml(&relationship("rId2", "urn:x", "https://x"));
        let two_relationship_parts = package_with_extra_parts(
            root.as_bytes(),
            &[("word/document.xml", b"x")],
            Some(child.as_bytes()),
        );
        assert_limit(
            &two_relationship_parts,
            SourceLimits::builder()
                .max_relationship_parts(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::RelationshipParts,
        );
        assert_limit(
            &exact,
            SourceLimits::builder()
                .max_relationship_xml_bytes(root.len() - 1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::RelationshipXmlBytes,
        );
        assert_limit(
            &two_relationship_parts,
            SourceLimits::builder()
                .max_total_relationship_xml_bytes(root.len() + child.len() - 1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::TotalRelationshipXmlBytes,
        );

        let two_relationships = relationships_xml(&format!(
            "{}{}",
            internal,
            relationship("rId2", "urn:x", "other.xml"),
        ));
        let two_edges = package_with_extra_parts(
            two_relationships.as_bytes(),
            &[("word/document.xml", b"x")],
            None,
        );
        assert_limit(
            &two_edges,
            SourceLimits::builder()
                .max_relationships_per_part(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::RelationshipsPerPart,
        );
        assert_limit(
            &two_edges,
            SourceLimits::builder()
                .max_relationships_per_part(2)
                .unwrap()
                .max_total_relationships(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::TotalRelationships,
        );
        assert_limit(
            &two_edges,
            SourceLimits::builder()
                .max_relationship_graph_nodes(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::RelationshipGraphNodes,
        );

        let event_bomb = relationships_xml(&format!("{internal}<!--a--><!--b-->"));
        assert_limit(
            &package_with_extra_parts(event_bomb.as_bytes(), &[("word/document.xml", b"x")], None),
            SourceLimits::builder()
                .max_events(5)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::Events,
        );
        assert_limit(
            &two_relationship_parts,
            SourceLimits::builder()
                .max_total_relationship_xml_events(7)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::TotalRelationshipXmlEvents,
        );

        let nested = relationships_xml("<Wrapper></Wrapper>");
        assert_limit(
            &package_with_extra_parts(nested.as_bytes(), &[("word/document.xml", b"x")], None),
            SourceLimits::builder()
                .max_depth(1)
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::Depth,
        );
        let encoded_type = format!("urn:{}", "&#x78;".repeat(10));
        let long_attribute = relationships_xml(&relationship("rId1", &encoded_type, "a"));
        assert_limit(
            &package_with_extra_parts(
                long_attribute.as_bytes(),
                &[("word/document.xml", b"x")],
                None,
            ),
            SourceLimits::builder()
                .max_xml_attribute_bytes(RELATIONSHIPS_CONTENT_TYPE.len())
                .unwrap()
                .max_relationship_target_bytes(RELATIONSHIPS_CONTENT_TYPE.len())
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::XmlAttributeBytes,
        );
        let external = relationships_xml(
            r#"<Relationship Id="rId1" Type="urn:x" Target="https://x" TargetMode="External"/>"#,
        );
        assert_limit(
            &package_with_extra_parts(external.as_bytes(), &[("word/document.xml", b"x")], None),
            SourceLimits::builder()
                .max_relationship_target_bytes("https://".len())
                .unwrap()
                .build()
                .unwrap(),
            SourceLimitKind::RelationshipTargetBytes,
        );
    }

    #[test]
    fn relationship_targets_preserve_fragments_and_typed_modes() {
        let xml = relationships_xml(
            r#"<Relationship Id="rId1" Type="urn:internal" Target="media/image.png?size=2#preview"/><Relationship Id="external" Type="urn:external" Target="mailto:dev@example.test?subject=Hi#body" TargetMode="External"/>"#,
        );
        let relationships = PackageReader::parse_rels_xml(xml.as_bytes(), "/word").unwrap();
        assert_eq!(relationships[0].target_mode, TargetMode::Internal);
        assert_eq!(
            relationships[0].target_partname().unwrap().as_str(),
            "/word/media/image.png"
        );
        assert_eq!(
            relationships[0].target_ref,
            "media/image.png?size=2#preview"
        );
        assert_eq!(relationships[1].target_mode, TargetMode::External);
        assert_eq!(
            relationships[1].target_ref,
            "mailto:dev@example.test?subject=Hi#body"
        );
    }

    #[test]
    fn package_rejects_multiple_core_properties_relationships() {
        let xml = relationships_xml(
            r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId2" Type="http://purl.oclc.org/ooxml/package/relationships/metadata/core-properties" Target="docProps/core2.xml"/>"#,
        );
        assert!(matches!(
            PackageReader::parse_rels_xml(xml.as_bytes(), "/"),
            Err(OpcError::MultipleCorePropertiesRelationships)
        ));
    }

    #[test]
    fn rejects_poi_relationships_entity_fixture() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/openxml4j/PackageRelsHasEntities.ooxml");
        let bytes = std::fs::read(path).unwrap();
        let physical = PhysPkgReader::new(&bytes, SourceLimits::default()).unwrap();
        let Err(error) = PackageReader::from_phys_reader(&physical) else {
            panic!("entity-bearing relationships fixture unexpectedly loaded")
        };
        assert!(matches!(error, OpcError::InvalidRelationshipsManifest(_)));
    }

    #[test]
    fn preserves_poi_special_relationship_targets_across_round_trip() {
        fn targets(package: &crate::OpcPackage) -> Vec<String> {
            let mut values: Vec<String> = package
                .rels()
                .iter()
                .chain(package.iter_parts().flat_map(|part| part.rels().iter()))
                .map(|relationship| relationship.target_ref().to_string())
                .collect();
            values.sort();
            values
        }

        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/openxml4j/50154.xlsx");
        let bytes = std::fs::read(path).unwrap();
        let package = crate::OpcPackage::from_bytes(&bytes, SourceLimits::default()).unwrap();
        let original_targets = targets(&package);
        assert!(original_targets.iter().any(|target| target.contains('#')));
        assert!(
            original_targets
                .iter()
                .any(|target| target.contains("Another Sheet"))
        );

        let serialized = crate::PackageWriter::to_bytes(&package).unwrap();
        let reloaded = crate::OpcPackage::from_bytes(&serialized, SourceLimits::default()).unwrap();
        assert_eq!(targets(&reloaded), original_targets);
    }

    /// Every OOXML package in the repository corpus, member by member,
    /// through the session-bearing structural accessor and through the
    /// archive's own one-shot read.
    fn ooxml_corpus() -> Vec<std::path::PathBuf> {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ooxml");
        let mut stack = vec![root];
        let mut fixtures = Vec::new();
        while let Some(directory) = stack.pop() {
            let Ok(entries) = std::fs::read_dir(&directory) else {
                continue;
            };
            for entry in entries.flatten() {
                let path = entry.path();
                if path.is_dir() {
                    stack.push(path);
                    continue;
                }
                let package = path
                    .extension()
                    .and_then(|extension| extension.to_str())
                    .is_some_and(|extension| {
                        matches!(
                            extension.to_ascii_lowercase().as_str(),
                            "docx"
                                | "docm"
                                | "dotx"
                                | "xlsx"
                                | "xlsm"
                                | "xlsb"
                                | "xltx"
                                | "pptx"
                                | "pptm"
                                | "potx"
                                | "ppsx"
                                | "thmx"
                        )
                    });
                if package {
                    fixtures.push(path);
                }
            }
        }
        fixtures.sort();
        fixtures
    }

    /// One `[Content_Types].xml` plus `count` relationship members, so that the
    /// threshold's counting rule is exercised with a non-relationship member
    /// present that must not be counted.
    fn archive_with_relationship_members(count: usize) -> Vec<u8> {
        let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
            soapberry_zip::office::StreamingArchiveLimits::default(),
        );
        writer
            .write_deflated(CONTENT_TYPES_MEMBER, b"<Types/>")
            .unwrap();
        for index in 0..count {
            writer
                .write_deflated(
                    &format!("part{index}/_rels/part{index}.xml.rels"),
                    b"<Relationships/>",
                )
                .unwrap();
        }
        writer.finish_to_bytes().unwrap()
    }

    #[test]
    fn a_session_is_kept_only_for_packages_above_the_member_threshold() {
        for (relationship_members, kept) in [
            (0usize, false),
            (1, false),
            (SESSION_MEMBER_THRESHOLD - 1, false),
            (SESSION_MEMBER_THRESHOLD, true),
            (SESSION_MEMBER_THRESHOLD + 4, true),
        ] {
            let bytes = archive_with_relationship_members(relationship_members);
            let length = bytes.len() as u64;
            let archive = soapberry_zip::office::IndexedArchive::from_reader(
                Cursor::new(bytes),
                length,
                soapberry_zip::office::ArchiveLimits::default(),
            )
            .unwrap();
            // The content-types member is present and is not a relationship
            // member, so it must not count towards the threshold.
            assert_eq!(archive.len(), relationship_members + 1);
            let sessioned = SessionedArchive::new(&archive);
            assert!(
                sessioned.session.borrow().is_none(),
                "no session exists before the pass reports its count"
            );
            let counted = archive
                .file_names()
                .filter(|member_name| PackageReader::is_relationship_member(member_name))
                .count();
            assert_eq!(counted, relationship_members);
            ArchiveAccess::note_relationship_member_count(&sessioned, counted);
            assert_eq!(
                sessioned.session.borrow().is_some(),
                kept,
                "{relationship_members} relationship members"
            );

            // Whichever side of the threshold the package falls, the bytes are
            // the archive's own.
            let names: Vec<String> = archive.file_names().map(str::to_string).collect();
            for name in &names {
                assert_eq!(
                    ArchiveAccess::read(&sessioned, name).unwrap(),
                    soapberry_zip::office::IndexedArchive::read(&archive, name).unwrap(),
                    "{relationship_members} relationship members, member {name}"
                );
            }
            assert_eq!(
                ArchiveAccess::read(&sessioned, "absent.bin")
                    .unwrap_err()
                    .to_string(),
                soapberry_zip::office::IndexedArchive::read(&archive, "absent.bin")
                    .unwrap_err()
                    .to_string()
            );
        }
    }

    #[test]
    fn sessioned_structural_reads_match_one_shot_reads_across_the_ooxml_corpus() {
        let fixtures = ooxml_corpus();
        assert!(
            fixtures.len() >= 100,
            "expected the OOXML corpus, found {} packages",
            fixtures.len()
        );
        let mut packages = 0usize;
        let mut members = 0usize;
        let mut with_session = 0usize;
        let mut without_session = 0usize;
        for path in fixtures {
            let bytes = std::fs::read(&path).unwrap();
            let length = bytes.len() as u64;
            let Ok(archive) = soapberry_zip::office::IndexedArchive::from_reader(
                Cursor::new(bytes),
                length,
                soapberry_zip::office::ArchiveLimits::default(),
            ) else {
                // A fixture that does not index at all refuses identically on
                // both paths, because neither has been reached yet.
                continue;
            };
            let sessioned = SessionedArchive::new(&archive);
            // Drive the same hook `source_catalog` drives, with the same count.
            ArchiveAccess::note_relationship_member_count(
                &sessioned,
                archive
                    .file_names()
                    .filter(|member_name| PackageReader::is_relationship_member(member_name))
                    .count(),
            );
            if sessioned.session.borrow().is_some() {
                with_session += 1;
            } else {
                without_session += 1;
            }
            packages += 1;

            let names: Vec<String> = archive.file_names().map(str::to_string).collect();
            assert_eq!(ArchiveAccess::len(&sessioned), archive.len());
            assert_eq!(
                sessioned.file_names().collect::<Vec<_>>(),
                names.iter().map(String::as_str).collect::<Vec<_>>()
            );

            for name in &names {
                let expected_metadata =
                    soapberry_zip::office::IndexedArchive::metadata(&archive, name);
                let actual_metadata = ArchiveAccess::metadata(&sessioned, name);
                assert_eq!(
                    format!("{actual_metadata:?}"),
                    format!("{expected_metadata:?}"),
                    "{} metadata for {name}",
                    path.display()
                );
                assert!(
                    ArchiveAccess::read_stored_borrowed(&sessioned, name)
                        .unwrap()
                        .is_none()
                );

                let expected = soapberry_zip::office::IndexedArchive::read(&archive, name);
                let actual = ArchiveAccess::read(&sessioned, name);
                match (expected, actual) {
                    (Ok(expected), Ok(actual)) => {
                        assert_eq!(actual, expected, "{} member {name}", path.display());
                    },
                    (Err(expected), Err(actual)) => {
                        assert_eq!(
                            actual.to_string(),
                            expected.to_string(),
                            "{} member {name}",
                            path.display()
                        );
                    },
                    (expected, actual) => panic!(
                        "{} member {name} diverged: {expected:?} then {actual:?}",
                        path.display()
                    ),
                }
                members += 1;
            }

            // A name that is not a member keeps the archive's own refusal, and
            // the session that saw it still reads the first member afterwards.
            let absent = "no-such-structural-member.bin";
            assert_eq!(
                ArchiveAccess::read(&sessioned, absent)
                    .unwrap_err()
                    .to_string(),
                soapberry_zip::office::IndexedArchive::read(&archive, absent)
                    .unwrap_err()
                    .to_string(),
                "{}",
                path.display()
            );
            if let Some(first) = names.first() {
                assert_eq!(
                    format!("{:?}", ArchiveAccess::read(&sessioned, first)),
                    format!(
                        "{:?}",
                        soapberry_zip::office::IndexedArchive::read(&archive, first)
                    ),
                    "{} member {first} after a refusal",
                    path.display()
                );
            }
        }
        assert!(
            packages >= 100 && members >= 1_000,
            "corpus too small: {packages} packages, {members} members"
        );
        // Both sides of the threshold are covered by the differential, so the
        // kept-session path and the one-shot path are each proven on real
        // packages rather than only on the synthetic threshold fixture.
        assert!(
            with_session > 0 && without_session > 0,
            "corpus exercises only one side of the threshold: \
             {with_session} with a session, {without_session} without"
        );
    }
}
