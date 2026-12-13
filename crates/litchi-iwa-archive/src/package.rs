//! Bounded raw package-entry ingress.
//!
//! This module owns the physical ZIP envelope used by mutable iWork package
//! snapshots. It returns ordered, owned entries and deliberately does not
//! validate format-specific paths or decode IWA messages; those policies stay
//! with the facade and the neutral component catalog respectively.

use std::collections::{HashMap, HashSet};
use std::fmt;
use std::io::{self, Write};
use std::mem::size_of;
use std::ops::Range;
use std::sync::Arc;

use flate2::Compression;
use flate2::write::DeflateEncoder;
use litchi_core::ReadAt;
use soapberry_zip::ZipArchive as RawZipArchive;

use crate::zip::{PhysicalEntry, PhysicalHeader, ZipArchive};
use crate::{Error, Limits, Result};

/// Archive-owned names for the neutral package-entry primitives.
//
// The physical ZIP projection in this module also has an [`Entry`] type. Keep
// these aliases distinct so format owners can name the archive-neutral
// copy-on-write values without accidentally importing the physical record.
#[doc(hidden)]
pub use litchi_iwa_package::{
    Entry as PackageEntry, EntryChangeKind as PackageEntryChangeKind,
    Error as PackageEntryStoreError, Patch,
};

pub use crate::package_state::{
    GetOrInsertError, PackageState, ParseError, is_legacy_operation_storage,
};
use soapberry_zip::office::StreamingArchiveWriter;

/// An immutable, clone-cheap owner for exact package bytes.
///
/// This owner accepts both the historical shared-slice representation and an
/// owned [`Vec`] representation. Converting a `Vec` retains its existing
/// payload allocation: only the small [`Arc`] control allocation is new.
/// Package facades can therefore publish a bounded reassembly buffer without
/// copying the complete package into a second allocation.
#[doc(hidden)]
#[derive(Clone)]
pub struct SharedBytes {
    storage: SharedBytesStorage,
}

#[derive(Clone)]
enum SharedBytesStorage {
    Slice(Arc<[u8]>),
    Vec(Arc<Vec<u8>>),
}

impl SharedBytes {
    /// Retain an existing immutable shared slice without copying it.
    #[must_use]
    pub const fn from_shared_slice(source: Arc<[u8]>) -> Self {
        Self {
            storage: SharedBytesStorage::Slice(source),
        }
    }

    /// Retain an owned byte vector without copying its payload allocation.
    #[must_use]
    pub(crate) fn from_owned_vec(source: Vec<u8>) -> Self {
        Self {
            storage: SharedBytesStorage::Vec(Arc::new(source)),
        }
    }

    /// Borrow the exact immutable bytes.
    #[must_use]
    pub fn as_slice(&self) -> &[u8] {
        match &self.storage {
            SharedBytesStorage::Slice(source) => source,
            SharedBytesStorage::Vec(source) => source,
        }
    }

    /// Return whether two handles retain the same underlying allocation.
    #[must_use]
    pub fn ptr_eq(left: &Self, right: &Self) -> bool {
        match (&left.storage, &right.storage) {
            (SharedBytesStorage::Slice(left), SharedBytesStorage::Slice(right)) => {
                Arc::ptr_eq(left, right)
            },
            (SharedBytesStorage::Vec(left), SharedBytesStorage::Vec(right)) => {
                Arc::ptr_eq(left, right)
            },
            (SharedBytesStorage::Slice(_), SharedBytesStorage::Vec(_))
            | (SharedBytesStorage::Vec(_), SharedBytesStorage::Slice(_)) => false,
        }
    }

    /// Clone the historical shared-slice handle when this owner has one.
    ///
    /// Owned-vector backing deliberately returns `None`; materializing an
    /// `Arc<[u8]>` would require another package-sized allocation and copy.
    #[must_use]
    pub(crate) fn shared_slice(&self) -> Option<Arc<[u8]>> {
        match &self.storage {
            SharedBytesStorage::Slice(source) => Some(Arc::clone(source)),
            SharedBytesStorage::Vec(_) => None,
        }
    }
}

impl AsRef<[u8]> for SharedBytes {
    fn as_ref(&self) -> &[u8] {
        self.as_slice()
    }
}

impl std::ops::Deref for SharedBytes {
    type Target = [u8];

    fn deref(&self) -> &Self::Target {
        self.as_slice()
    }
}

impl fmt::Debug for SharedBytes {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        let backing = match self.storage {
            SharedBytesStorage::Slice(_) => "shared-slice",
            SharedBytesStorage::Vec(_) => "owned-vector",
        };
        formatter
            .debug_struct("SharedBytes")
            .field("len", &self.len())
            .field("backing", &backing)
            .finish()
    }
}

impl PartialEq for SharedBytes {
    fn eq(&self, other: &Self) -> bool {
        Self::ptr_eq(self, other) || self.as_slice() == other.as_slice()
    }
}

impl Eq for SharedBytes {}

#[derive(Debug)]
struct PreparedEdit<'a> {
    data: &'a [u8],
    compressed_size: usize,
    crc32: u32,
    uncompressed_size: u64,
    descriptor_start: Option<usize>,
}

#[derive(Debug, Clone, Copy)]
struct ReassemblyShape {
    base_offset: u64,
}

#[derive(Debug, Clone, Copy)]
struct MatchedEdit<'a> {
    index: usize,
    edit: EntryEdit<'a>,
    descriptor_start: Option<usize>,
}

#[derive(Debug)]
struct CountingBuffer {
    written: usize,
    maximum: usize,
}

impl CountingBuffer {
    const fn new(maximum: usize) -> Self {
        Self {
            written: 0,
            maximum,
        }
    }

    const fn written(&self) -> usize {
        self.written
    }
}

impl Write for CountingBuffer {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let new_len = self
            .written
            .checked_add(bytes.len())
            .ok_or_else(|| io::Error::other("bounded ZIP buffer length overflows usize"))?;
        if new_len > self.maximum {
            return Err(io::Error::other("bounded ZIP output limit exceeded"));
        }
        self.written = new_len;
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

struct OutputBuffer<'a> {
    output: &'a mut Vec<u8>,
    written: usize,
    maximum: usize,
}

impl<'a> OutputBuffer<'a> {
    const fn new(output: &'a mut Vec<u8>, maximum: usize) -> Self {
        Self {
            output,
            written: 0,
            maximum,
        }
    }

    const fn written(&self) -> usize {
        self.written
    }
}

impl Write for OutputBuffer<'_> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let new_len = self
            .written
            .checked_add(bytes.len())
            .ok_or_else(|| io::Error::other("bounded ZIP output length overflows usize"))?;
        if new_len > self.maximum {
            return Err(io::Error::other(
                "edited ZIP member exceeded its measured compressed size",
            ));
        }
        let capacity_end = self
            .output
            .len()
            .checked_add(bytes.len())
            .ok_or_else(|| io::Error::other("ZIP output capacity overflows usize"))?;
        if capacity_end > self.output.capacity() {
            return Err(io::Error::other(
                "prepared ZIP output capacity is smaller than its measured size",
            ));
        }
        self.output.extend_from_slice(bytes);
        self.written = new_len;
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

/// Explicit ceilings for the allocation-bearing phase of one prepared ZIP
/// reassembly.
///
/// [`Limits`] continues to govern source parsing, mutation validation, member
/// compression, and the exact output-size preflight. These ceilings are
/// intentionally separate: a caller can account the final output and offset
/// workspace together with allocations owned by its larger transaction before
/// allowing [`PreparedReassembly::execute`] to reserve anything.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReassemblyExecutionLimits {
    /// Maximum final ZIP bytes that may be retained by execution.
    pub max_output_bytes: usize,
    /// Maximum number of retained and inserted local-offset slots.
    pub max_offset_count: usize,
    /// Maximum scratch bytes, including local-offset storage.
    pub max_scratch_bytes: usize,
    /// Maximum bytes retained by the final candidate.
    pub max_retained_bytes: usize,
    /// Maximum final Vec allocation events (output plus offset workspace).
    pub max_allocations: usize,
}

impl ReassemblyExecutionLimits {
    /// Build explicit ceilings for the allocation-bearing execution phase.
    #[must_use]
    pub const fn new(
        max_output_bytes: usize,
        max_offset_count: usize,
        max_scratch_bytes: usize,
        max_retained_bytes: usize,
        max_allocations: usize,
    ) -> Self {
        Self {
            max_output_bytes,
            max_offset_count,
            max_scratch_bytes,
            max_retained_bytes,
            max_allocations,
        }
    }
}

/// Exact requirements reported by an output-free reassembly preflight.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReassemblyExecutionRequirements {
    output_bytes: usize,
    offset_count: usize,
    scratch_bytes: usize,
    retained_bytes: usize,
    allocations: usize,
}

impl ReassemblyExecutionRequirements {
    /// Exact final ZIP bytes written by execution.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Exact number of retained and inserted local-offset slots required.
    #[must_use]
    pub const fn offset_count(self) -> usize {
        self.offset_count
    }

    /// Exact offset workspace bytes required by execution.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Bytes retained by the final candidate output.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Final allocation events (one output Vec, plus offsets for a rebuild).
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Return inclusive ceilings that exactly admit this prepared plan.
    #[must_use]
    pub const fn exact_limits(self) -> ReassemblyExecutionLimits {
        ReassemblyExecutionLimits::new(
            self.output_bytes,
            self.offset_count,
            self.scratch_bytes,
            self.retained_bytes,
            self.allocations,
        )
    }
}

/// Output-free, source-authoritative ZIP reassembly plan.
///
/// The plan borrows the catalog source and edited payloads. Preparation parses
/// and validates the physical ZIP, measures each replacement (including exact
/// DEFLATE output) through a counting sink, and computes the complete output
/// size without allocating a compressed replacement or final output buffer.
/// Execute consumes the plan, reserves only the reported final workspaces, and
/// compresses edited members directly into the final output.
pub struct PreparedReassembly<'source> {
    source: &'source [u8],
    archive: Option<ZipArchive<'source>>,
    shape: Option<ReassemblyShape>,
    prepared: HashMap<usize, PreparedEdit<'source>>,
    deleted: HashSet<usize>,
    insertions: Vec<PreparedInsertion<'source>>,
    limits: Limits,
    output_size: usize,
    requirements: ReassemblyExecutionRequirements,
}

impl PreparedReassembly<'_> {
    /// Return the exact output and allocation requirements for execution.
    #[must_use]
    pub const fn execution_requirements(&self) -> ReassemblyExecutionRequirements {
        self.requirements
    }

    /// Return the exact output byte count computed before final allocation.
    #[must_use]
    pub const fn output_bytes(&self) -> usize {
        self.output_size
    }

    /// Execute the prepared plan under explicit allocation ceilings.
    pub fn execute(self, limits: ReassemblyExecutionLimits) -> Result<Vec<u8>> {
        check_reassembly_execution_limits(self.requirements, limits)?;
        let Some(archive) = self.archive else {
            let mut output = Vec::new();
            output
                .try_reserve_exact(self.output_size)
                .map_err(|_error| Error::Allocation {
                    resource: "reassembly output",
                    amount: self.output_size,
                })?;
            output.extend_from_slice(self.source);
            if output.len() != self.output_size {
                return Err(Error::Reassembly(
                    "prepared no-op output size changed during execution".to_owned(),
                ));
            }
            return Ok(output);
        };
        let shape = self.shape.ok_or_else(|| {
            Error::Reassembly("prepared rebuild is missing its ZIP shape".to_owned())
        })?;

        let physical_count = archive.physical_entries().count();
        let offset_count = physical_count
            .checked_add(self.insertions.len())
            .ok_or_else(|| {
                Error::Reassembly(
                    "reassembled ZIP offset count overflows during execution".to_owned(),
                )
            })?;
        let mut local_offsets = Vec::new();
        local_offsets
            .try_reserve_exact(offset_count)
            .map_err(|_error| Error::Allocation {
                resource: "reassembled ZIP local offsets",
                amount: offset_count,
            })?;
        local_offsets.resize(offset_count, None);
        let mut insertion_cursor = 0usize;

        let mut output = Vec::new();
        output
            .try_reserve_exact(self.output_size)
            .map_err(|_error| Error::Allocation {
                resource: "reassembled ZIP output",
                amount: self.output_size,
            })?;

        let prelude_end = archive
            .physical_entries()
            .next()
            .map_or(archive.directory_offset(), |entry| {
                entry.local_record().start
            });
        output.extend_from_slice(&self.source[..prelude_end]);

        let mut logical_position = 0usize;
        for (index, physical) in archive.physical_entries().enumerate() {
            if !physical.is_directory() {
                append_inserted_locals_at(
                    &mut output,
                    &self.insertions,
                    logical_position,
                    &mut insertion_cursor,
                    physical_count,
                    &mut local_offsets,
                )?;
            }
            if self.deleted.contains(&index) {
                if !physical.is_directory() {
                    logical_position = logical_position.checked_add(1).ok_or_else(|| {
                        Error::Reassembly(
                            "logical ZIP member position overflows during publication".to_owned(),
                        )
                    })?;
                }
                continue;
            }
            let local_offset = u64::try_from(output.len()).map_err(|_error| {
                Error::InvalidBundle("reassembled local offset does not fit u64".to_owned())
            })?;
            let offset = local_offsets.get_mut(index).ok_or_else(|| {
                Error::Reassembly("reassembled local offset slot is missing".to_owned())
            })?;
            *offset = Some(local_offset);
            if let Some(edit) = self.prepared.get(&index) {
                append_edited_local(&mut output, self.source, physical, edit)?;
            } else {
                output.extend_from_slice(&self.source[physical.local_record()]);
            }
            if !physical.is_directory() {
                logical_position = logical_position.checked_add(1).ok_or_else(|| {
                    Error::Reassembly(
                        "logical ZIP member position overflows during publication".to_owned(),
                    )
                })?;
            }
        }
        append_inserted_locals_at(
            &mut output,
            &self.insertions,
            logical_position,
            &mut insertion_cursor,
            physical_count,
            &mut local_offsets,
        )?;
        if insertion_cursor != self.insertions.len() {
            return Err(Error::Reassembly(
                "prepared inserted positions were not fully published".to_owned(),
            ));
        }

        let new_directory_offset = u64::try_from(output.len()).map_err(|_error| {
            Error::InvalidBundle("reassembled central directory offset does not fit u64".to_owned())
        })?;
        for physical_index in archive.physical_indices_in_central_order() {
            if self.deleted.contains(&physical_index) {
                continue;
            }
            let physical = archive.physical_entry(physical_index).ok_or_else(|| {
                Error::Reassembly("central order references a missing ZIP entry".to_owned())
            })?;
            let local_offset = local_offsets
                .get(physical_index)
                .copied()
                .flatten()
                .ok_or_else(|| {
                    Error::Reassembly(
                        "retained central record has no reassembled local offset".to_owned(),
                    )
                })?;
            let start = output.len();
            output.extend_from_slice(&self.source[physical.central_record()]);
            patch_central_record(
                &mut output[start..],
                local_offset,
                self.prepared.get(&physical_index),
                shape.base_offset,
            )?;
        }
        for (insertion_index, insertion) in self.insertions.iter().enumerate() {
            let local_offset = local_offsets
                .get(physical_count.checked_add(insertion_index).ok_or_else(|| {
                    Error::Reassembly(
                        "reassembled inserted offset index overflows during publication".to_owned(),
                    )
                })?)
                .copied()
                .flatten();
            append_inserted_central(
                &mut output,
                insertion.request,
                local_offset,
                shape.base_offset,
            )?;
        }
        let new_directory_size = output
            .len()
            .checked_sub(usize::try_from(new_directory_offset).map_err(|_error| {
                Error::Reassembly("reassembled central offset does not fit usize".to_owned())
            })?)
            .ok_or_else(|| {
                Error::Reassembly("reassembled central directory range is invalid".to_owned())
            })?;
        let retained_count = physical_count
            .checked_sub(self.deleted.len())
            .and_then(|count| count.checked_add(self.insertions.len()))
            .ok_or_else(|| {
                Error::Reassembly(
                    "reassembled ZIP entry count overflows during publication".to_owned(),
                )
            })?;
        let tail_start = output.len();
        output.extend_from_slice(&self.source[archive.eocd_offset()..]);
        patch_end_of_central_directory(
            &mut output[tail_start..],
            new_directory_offset,
            shape.base_offset,
            new_directory_size,
            retained_count,
        )?;
        if output.len() != self.output_size {
            return Err(Error::Reassembly(format!(
                "reassembled ZIP size changed during publication (planned {}, wrote {})",
                self.output_size,
                output.len()
            )));
        }
        if !self.insertions.is_empty() {
            verify_inserted_reassembly(
                &output,
                &archive,
                &self.prepared,
                &self.deleted,
                &self.insertions,
                self.limits,
            )?;
        }
        Ok(output)
    }
}

fn reassembly_execution_requirements(
    output_size: usize,
    offset_count: usize,
    noop: bool,
) -> Result<ReassemblyExecutionRequirements> {
    let offset_bytes = if noop {
        0
    } else {
        offset_count
            .checked_mul(size_of::<Option<u64>>())
            .ok_or(Error::Allocation {
                resource: "reassembled ZIP local offsets",
                amount: offset_count,
            })?
    };
    Ok(ReassemblyExecutionRequirements {
        output_bytes: output_size,
        offset_count,
        scratch_bytes: offset_bytes,
        retained_bytes: output_size,
        allocations: if noop { 1 } else { 2 },
    })
}

fn check_reassembly_execution_limits(
    requirements: ReassemblyExecutionRequirements,
    limits: ReassemblyExecutionLimits,
) -> Result<()> {
    if requirements.output_bytes > limits.max_output_bytes {
        return Err(Error::Limit {
            kind: crate::LimitKind::OutputBytes,
            observed: requirements.output_bytes as u64,
            maximum: limits.max_output_bytes as u64,
        });
    }
    if requirements.offset_count > limits.max_offset_count {
        return Err(Error::Allocation {
            resource: "reassembled ZIP local offsets",
            amount: requirements.offset_count,
        });
    }
    if requirements.scratch_bytes > limits.max_scratch_bytes {
        return Err(Error::Allocation {
            resource: "reassembled ZIP scratch bytes",
            amount: requirements.scratch_bytes,
        });
    }
    if requirements.retained_bytes > limits.max_retained_bytes {
        return Err(Error::Allocation {
            resource: "reassembled ZIP retained output",
            amount: requirements.retained_bytes,
        });
    }
    if requirements.allocations > limits.max_allocations {
        return Err(Error::Allocation {
            resource: "reassembled ZIP allocation events",
            amount: requirements.allocations,
        });
    }
    Ok(())
}

/// A raw ZIP entry record retained for an exact preserve-mode write.
///
/// The local record includes the local header, compressed bytes, data
/// descriptor, and any bytes before the next local record or central
/// directory. The central record is retained separately because ZIP stores it
/// in a different part of the archive. Neither view is normalized.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RawEntryRecord {
    source: SharedBytes,
    local_record: Range<usize>,
    compressed_data: Range<usize>,
    central_directory_record: Range<usize>,
}

impl RawEntryRecord {
    fn new(source: SharedBytes, entry: &PhysicalEntry) -> Self {
        Self {
            source,
            local_record: entry.local_record(),
            compressed_data: entry.compressed_data_range(),
            central_directory_record: entry.central_record(),
        }
    }

    /// Borrow the exact local record bytes.
    #[must_use]
    pub fn local_record(&self) -> &[u8] {
        &self.source[self.local_record.clone()]
    }

    /// Borrow the exact compressed data bytes.
    #[must_use]
    pub fn compressed_data(&self) -> &[u8] {
        &self.source[self.compressed_data.clone()]
    }

    /// Borrow the exact central-directory record bytes.
    #[must_use]
    pub fn central_directory_record(&self) -> &[u8] {
        &self.source[self.central_directory_record.clone()]
    }
}

/// The raw timestamp fields from one ZIP header.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DosDateTime {
    time: u16,
    date: u16,
}

impl DosDateTime {
    /// Return the original packed DOS time field.
    #[must_use]
    pub const fn time(self) -> u16 {
        self.time
    }

    /// Return the original packed DOS date field.
    #[must_use]
    pub const fn date(self) -> u16 {
        self.date
    }
}

/// Physical metadata from one local or central ZIP header.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct HeaderMetadata {
    version_needed: u16,
    flags: u16,
    compression_method: u16,
    last_modified: DosDateTime,
    name: Box<[u8]>,
    extra: Box<[u8]>,
    comment: Box<[u8]>,
}

impl HeaderMetadata {
    /// Return the ZIP version needed to extract this header's member.
    #[must_use]
    pub const fn version_needed(&self) -> u16 {
        self.version_needed
    }

    /// Return the original general-purpose bit flags.
    #[must_use]
    pub const fn flags(&self) -> u16 {
        self.flags
    }

    /// Return the original numeric ZIP compression method.
    #[must_use]
    pub const fn compression_method(&self) -> u16 {
        self.compression_method
    }

    /// Return the original packed DOS modification timestamp.
    #[must_use]
    pub const fn last_modified(&self) -> DosDateTime {
        self.last_modified
    }

    /// Borrow the exact header filename bytes.
    #[must_use]
    pub fn name(&self) -> &[u8] {
        &self.name
    }

    /// Borrow the exact header extra-field bytes.
    #[must_use]
    pub fn extra(&self) -> &[u8] {
        &self.extra
    }

    /// Borrow the exact header comment bytes.
    #[must_use]
    pub fn comment(&self) -> &[u8] {
        &self.comment
    }
}

/// All physical metadata needed to describe one ZIP member.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EntryMetadata {
    local: HeaderMetadata,
    central: HeaderMetadata,
    compressed_size: u64,
    uncompressed_size: u64,
    crc32: u32,
}

impl EntryMetadata {
    fn new(entry: &PhysicalEntry) -> Self {
        Self {
            local: header_metadata(entry.local_header()),
            central: header_metadata(entry.central_header()),
            compressed_size: entry.compressed_size(),
            uncompressed_size: entry.uncompressed_size(),
            crc32: entry.crc32(),
        }
    }

    /// Return metadata from the local file header.
    #[must_use]
    pub const fn local(&self) -> &HeaderMetadata {
        &self.local
    }

    /// Return metadata from the central-directory header.
    #[must_use]
    pub const fn central(&self) -> &HeaderMetadata {
        &self.central
    }

    /// Return the central directory's declared compressed size.
    #[must_use]
    pub const fn compressed_size(&self) -> u64 {
        self.compressed_size
    }

    /// Return the central directory's declared uncompressed size.
    #[must_use]
    pub const fn uncompressed_size(&self) -> u64 {
        self.uncompressed_size
    }

    /// Return the central directory's declared CRC-32.
    #[must_use]
    pub const fn crc32(&self) -> u32 {
        self.crc32
    }
}

/// The safe distinction between decoded content and an unsupported physical
/// member.
#[derive(Debug, Clone, Copy)]
pub enum EntryPayload<'a> {
    /// The member was decoded by the bounded ZIP reader.
    Decoded(&'a [u8]),
    /// The member's compression method is unsupported; use its raw record.
    Opaque(&'a RawEntryRecord),
}

/// Replace the decoded payload of one existing ZIP member during a bounded
/// physical reassembly.
///
/// An edit is addressed by the catalog's normalized member name. It cannot
/// add, remove, rename, or reorder members. Store and Deflate members are
/// re-encoded with their original compression method; unsupported methods are
/// rejected when selected for editing and remain byte-for-byte untouched when
/// not selected.
#[derive(Debug, Clone, Copy)]
pub struct EntryEdit<'a> {
    name: &'a str,
    data: &'a [u8],
}

impl<'a> EntryEdit<'a> {
    /// Build an edit for one existing normalized member name.
    #[must_use]
    pub const fn new(name: &'a str, data: &'a [u8]) -> Self {
        Self { name, data }
    }

    /// Return the normalized member name used for lookup.
    #[must_use]
    pub const fn name(self) -> &'a str {
        self.name
    }

    /// Borrow the replacement decoded payload.
    #[must_use]
    pub const fn data(self) -> &'a [u8] {
        self.data
    }
}

/// Insert one new stored ZIP member during a bounded physical reassembly.
///
/// The request is deliberately separate from [`EntryEdit`] and deletion
/// names: an insertion can never silently turn into a replacement or a
/// delete-and-recreate operation. `new` appends after all existing logical
/// members. [`Self::at`] injects the member before the existing logical member
/// at the supplied zero-based position. Positions refer to the source
/// snapshot before edits or deletions are applied; equal positions retain the
/// request order. Directory records are not logical members and remain in
/// their original physical positions.
///
/// Inserted records use a canonical UTF-8 Store header with no extra fields,
/// descriptor, or comment. Existing records are copied byte-for-byte except
/// for the offset and archive-count fields that ZIP requires after a local
/// record is injected.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct EntryInsertion<'a> {
    name: &'a str,
    data: &'a [u8],
    position: Option<usize>,
}

impl<'a> EntryInsertion<'a> {
    /// Build an insertion appended after every existing logical member.
    #[must_use]
    pub const fn new(name: &'a str, data: &'a [u8]) -> Self {
        Self {
            name,
            data,
            position: None,
        }
    }

    /// Build an insertion before the source logical member at `position`.
    ///
    /// `position == 0` inserts before the first logical member, while a
    /// position equal to the source logical-member count is equivalent to an
    /// append. The position is checked against the source during preparation;
    /// this constructor is allocation-free and cannot fail.
    #[must_use]
    pub const fn at(position: usize, name: &'a str, data: &'a [u8]) -> Self {
        Self {
            name,
            data,
            position: Some(position),
        }
    }

    /// Build an explicitly named append request.
    ///
    /// This spelling is useful at call sites that construct a mixed list of
    /// positioned and appended requests.
    #[must_use]
    pub const fn append(name: &'a str, data: &'a [u8]) -> Self {
        Self::new(name, data)
    }

    /// Return the requested normalized member name.
    #[must_use]
    pub const fn name(self) -> &'a str {
        self.name
    }

    /// Borrow the decoded payload that will be stored in the new member.
    #[must_use]
    pub const fn data(self) -> &'a [u8] {
        self.data
    }

    /// Return the source logical-member position, or `None` for append.
    #[must_use]
    pub const fn position(self) -> Option<usize> {
        self.position
    }
}

#[derive(Debug, Clone, Copy)]
struct PreparedInsertion<'a> {
    position: usize,
    request: EntryInsertion<'a>,
}

/// A process-local pair of exact immutable shared-slice artifacts.
#[derive(Clone, PartialEq, Eq)]
pub struct ExactArtifacts {
    source: Arc<[u8]>,
    target: Arc<[u8]>,
    source_fingerprint: u64,
    target_fingerprint: u64,
}

impl fmt::Debug for ExactArtifacts {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ExactArtifacts")
            .field("source_fingerprint", &self.source_fingerprint)
            .field("target_fingerprint", &self.target_fingerprint)
            .finish_non_exhaustive()
    }
}

impl ExactArtifacts {
    /// Retain one exact source/target artifact pair.
    /// Return the source artifact's compact diagnostic fingerprint.
    #[must_use]
    pub fn new(source: Arc<[u8]>, target: Arc<[u8]>) -> Self {
        let source_fingerprint = diagnostic_fingerprint(&source);
        let target_fingerprint = if Arc::ptr_eq(&source, &target) {
            source_fingerprint
        } else {
            diagnostic_fingerprint(&target)
        };
        Self {
            source,
            target,
            source_fingerprint,
            target_fingerprint,
        }
    }

    /// Return the target artifact's compact diagnostic fingerprint.
    #[must_use]
    pub const fn source_fingerprint(&self) -> u64 {
        self.source_fingerprint
    }

    /// Return whether `candidate` exactly matches the retained source.
    #[must_use]
    pub const fn target_fingerprint(&self) -> u64 {
        self.target_fingerprint
    }

    /// Return whether source and target are byte-for-byte identical.
    #[must_use]
    pub fn authorizes_source(&self, candidate: &Arc<[u8]>) -> bool {
        Arc::ptr_eq(candidate, &self.source) || candidate.as_ref() == self.source.as_ref()
    }

    /// Return the exact target-to-source inverse pair.
    #[must_use]
    pub fn is_byte_noop(&self) -> bool {
        Arc::ptr_eq(&self.source, &self.target) || self.source.as_ref() == self.target.as_ref()
    }

    /// Clone the retained source allocation without copying bytes.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            source: Arc::clone(&self.target),
            target: Arc::clone(&self.source),
            source_fingerprint: self.target_fingerprint,
            target_fingerprint: self.source_fingerprint,
        }
    }

    /// Clone the retained target allocation without copying bytes.
    #[must_use]
    pub fn source(&self) -> Arc<[u8]> {
        Arc::clone(&self.source)
    }

    #[must_use]
    pub fn target(&self) -> Arc<[u8]> {
        Arc::clone(&self.target)
    }
}

/// An error constructing or applying a process-local physical iWork package
/// patch.
#[derive(Debug, thiserror::Error)]
pub enum ReassemblyPatchError {
    /// The bounded physical reassembler rejected the source or requested
    /// mutation before a patch artifact was constructed.
    #[error(transparent)]
    Archive(#[from] Error),

    /// The candidate source does not exactly match the retained source.
    #[error("iWork archive patch source does not match its exact source artifact")]
    Conflict,

    /// The changed patch cannot assume that an iWork source is unsigned.
    #[error(
        "iWork changed physical patches require an explicit signature policy for signed or opaque source provenance"
    )]
    SignedSourceRequiresExplicitPolicy,

    /// The exact target copy could not be reserved.
    #[error("iWork archive patch allocation failed for {amount} bytes")]
    Allocation {
        /// Number of target bytes that could not be reserved.
        amount: usize,
    },
}

/// A process-local, exact-source-checked physical iWork package patch.
///
/// The patch retains immutable source and target ZIP artifacts and makes no
/// semantic claims about their members. It is therefore suitable for the
/// bounded low-level reassembly boundary, while semantic format owners remain
/// responsible for validating their own projected state before publication.
/// Changed patches are intentionally unsigned-only: this crate does not own a
/// complete iWork signature grammar, so signature-like member names and any
/// opaque member provenance are refused with
/// [`ReassemblyPatchError::SignedSourceRequiresExplicitPolicy`]. The exact
/// no-op path remains allowed and retains one shared source owner for both
/// patch directions. Changed targets retain the bounded reassembler's owned
/// `Vec` through [`SharedBytes`] without a package-sized `Arc` conversion.
/// Fingerprints are compact diagnostics only; [`Self::apply`] authorizes a
/// source with a complete byte comparison. The patch is not a durable or
/// serialized interchange format.
#[derive(Clone, PartialEq, Eq)]
pub struct ReassemblyPatch {
    artifacts: OwnedExactArtifacts,
}

impl fmt::Debug for ReassemblyPatch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ReassemblyPatch")
            .field("source_fingerprint", &self.source_fingerprint())
            .field("target_fingerprint", &self.target_fingerprint())
            .finish_non_exhaustive()
    }
}

impl ReassemblyPatch {
    fn new(source: SharedBytes, target: SharedBytes) -> Self {
        Self {
            artifacts: OwnedExactArtifacts::new(source, target),
        }
    }

    /// Return the source artifact's compact diagnostic fingerprint.
    #[must_use]
    pub const fn source_fingerprint(&self) -> u64 {
        self.artifacts.source_fingerprint()
    }

    /// Return the target artifact's compact diagnostic fingerprint.
    #[must_use]
    pub const fn target_fingerprint(&self) -> u64 {
        self.artifacts.target_fingerprint()
    }

    /// Return whether source and target are byte-for-byte identical.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        self.artifacts.is_byte_noop()
    }

    /// Return the exact target-to-source inverse patch.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            artifacts: self.artifacts.inverse(),
        }
    }

    /// Apply this patch to an exact source artifact.
    ///
    /// The candidate may use a different allocation, but its complete bytes
    /// must match the retained source. The returned bytes are an exact copy of
    /// the retained target artifact. A source conflict is rejected before any
    /// target allocation occurs.
    ///
    /// # Errors
    ///
    /// Returns [`ReassemblyPatchError::Conflict`] for a foreign or stale
    /// source, or [`ReassemblyPatchError::Allocation`] when the target copy
    /// cannot be reserved.
    pub fn apply(&self, source: &[u8]) -> std::result::Result<Vec<u8>, ReassemblyPatchError> {
        if !self.artifacts.authorizes_bytes(source) {
            return Err(ReassemblyPatchError::Conflict);
        }
        let target = self.artifacts.target_owner();
        let mut copy = Vec::new();
        copy.try_reserve_exact(target.len()).map_err(|_error| {
            ReassemblyPatchError::Allocation {
                amount: target.len(),
            }
        })?;
        copy.extend_from_slice(target.as_ref());
        Ok(copy)
    }
}

/// A process-local pair of exact immutable package byte owners.
///
/// Focused semantic patches can retain this pair instead of independently
/// reimplementing source-byte authorization and source/target ownership. The
/// complete source and target allocations are retained behind private,
/// immutable handles for the lifetime of the pair. Cloning and inversion are
/// `O(1)` [`Arc`] operations; constructing the pair reads each distinct
/// artifact allocation once to cache compact diagnostic fingerprints.
///
/// Fingerprints are diagnostics only. They never authorize patch application:
/// [`Self::authorizes_owner`] requires either allocation identity or one exact
/// byte comparison. This type is process-local in-memory state, not a compact
/// or durable patch serialization format.
#[derive(Clone, PartialEq, Eq)]
#[doc(hidden)]
pub struct OwnedExactArtifacts {
    source: SharedBytes,
    target: SharedBytes,
    source_fingerprint: u64,
    target_fingerprint: u64,
}

impl fmt::Debug for OwnedExactArtifacts {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("OwnedExactArtifacts")
            .field("source_fingerprint", &self.source_fingerprint)
            .field("target_fingerprint", &self.target_fingerprint)
            .finish_non_exhaustive()
    }
}

impl OwnedExactArtifacts {
    /// Retain one exact source/target artifact pair.
    ///
    /// The supplied allocations are owned immutably and are never exposed as
    /// mutable or borrowed raw slices. Callers remain responsible for
    /// constructing the target through their bounded, semantically verified
    /// focused transaction.
    ///
    /// # Costs
    ///
    /// Reads each distinct complete artifact once to cache diagnostics.
    /// Retain one exact source/target owner pair without copying payloads.
    #[doc(hidden)]
    #[must_use]
    pub fn new(source: SharedBytes, target: SharedBytes) -> Self {
        let source_fingerprint = diagnostic_fingerprint(&source);
        let target_fingerprint = if SharedBytes::ptr_eq(&source, &target) {
            source_fingerprint
        } else {
            diagnostic_fingerprint(&target)
        };
        Self {
            source,
            target,
            source_fingerprint,
            target_fingerprint,
        }
    }

    /// Return the source artifact's compact diagnostic fingerprint.
    ///
    /// This value is not collision-resistant and never authorizes source
    /// identity. Use [`Self::authorizes_owner`] for exact authorization.
    #[must_use]
    pub const fn source_fingerprint(&self) -> u64 {
        self.source_fingerprint
    }

    /// Return the target artifact's compact diagnostic fingerprint.
    ///
    /// This value is not collision-resistant and is not an artifact identity.
    #[must_use]
    pub const fn target_fingerprint(&self) -> u64 {
        self.target_fingerprint
    }

    /// Return whether `candidate` is the exact retained source artifact.
    #[doc(hidden)]
    ///
    /// Allocation identity is an `O(1)` fast path. A different allocation is
    /// authorized only by one complete byte equality comparison. Cached
    /// fingerprints do not participate in this decision.
    #[must_use]
    pub fn authorizes_owner(&self, candidate: &SharedBytes) -> bool {
        SharedBytes::ptr_eq(candidate, &self.source) || candidate.as_ref() == self.source.as_ref()
    }

    /// Return whether `candidate` exactly matches the retained source bytes.
    ///
    /// This borrowed form avoids allocating a temporary owner merely to
    /// perform the exact source check; compact fingerprints remain
    /// diagnostics only.
    #[must_use]
    fn authorizes_bytes(&self, candidate: &[u8]) -> bool {
        candidate == self.source.as_ref()
    }

    /// Return whether source and target are byte-for-byte identical.
    ///
    /// Allocation identity is an `O(1)` fast path; otherwise this reads the
    /// artifacts for exact equality. Fingerprint equality is insufficient.
    #[must_use]
    pub fn is_byte_noop(&self) -> bool {
        SharedBytes::ptr_eq(&self.source, &self.target)
            || self.source.as_ref() == self.target.as_ref()
    }

    /// Return the exact target-to-source inverse pair.
    ///
    /// This only clones and swaps shared handles and cached diagnostics.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            source: self.target.clone(),
            target: self.source.clone(),
            source_fingerprint: self.target_fingerprint,
            target_fingerprint: self.source_fingerprint,
        }
    }

    /// Clone the retained exact source owner without copying bytes.
    #[doc(hidden)]
    #[must_use]
    pub fn source_owner(&self) -> SharedBytes {
        self.source.clone()
    }

    /// Clone the retained exact target owner without copying bytes.
    #[doc(hidden)]
    #[must_use]
    pub fn target_owner(&self) -> SharedBytes {
        self.target.clone()
    }
}

/// One ordered package member with its physical ZIP provenance.
#[derive(Debug)]
pub struct Entry {
    name: Box<str>,
    decoded: Option<Vec<u8>>,
    raw_name: Box<[u8]>,
    metadata: EntryMetadata,
    raw_record: RawEntryRecord,
    opaque: bool,
}

impl Entry {
    fn new(
        name: &str,
        decoded: Option<Vec<u8>>,
        raw_name: Box<[u8]>,
        metadata: EntryMetadata,
        raw_record: RawEntryRecord,
        opaque: bool,
    ) -> Self {
        Self {
            name: name.into(),
            decoded,
            raw_name,
            metadata,
            raw_record,
            opaque,
        }
    }

    /// Borrow the physical member name in source order.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Borrow the decoded member payload.
    ///
    /// For an opaque entry this returns the raw compressed byte stream for
    /// compatibility with the original payload accessor. Use the structured
    /// payload or opaque flag before interpreting it.
    #[must_use]
    pub fn data(&self) -> &[u8] {
        self.decoded
            .as_deref()
            .unwrap_or_else(|| self.raw_record.compressed_data())
    }

    /// Borrow the exact central-directory filename bytes.
    #[must_use]
    pub fn raw_name(&self) -> &[u8] {
        &self.raw_name
    }

    /// Borrow the preserved physical metadata.
    #[must_use]
    pub const fn metadata(&self) -> &EntryMetadata {
        &self.metadata
    }

    /// Borrow the preserved raw ZIP records.
    #[must_use]
    pub const fn raw_record(&self) -> &RawEntryRecord {
        &self.raw_record
    }

    /// Return whether the compression method was not decoded by this crate.
    #[must_use]
    pub const fn is_opaque(&self) -> bool {
        self.opaque
    }

    /// Return decoded content or the opaque raw-record provenance.
    #[must_use]
    pub fn payload(&self) -> EntryPayload<'_> {
        if self.opaque {
            EntryPayload::Opaque(&self.raw_record)
        } else {
            EntryPayload::Decoded(self.data())
        }
    }

    /// Consume the entry, copying the payload only when it borrows the ZIP source.
    ///
    /// For an opaque entry, the returned bytes are the raw compressed stream;
    /// callers must retain the raw record when they need preserve-mode
    /// serialization.
    #[must_use]
    pub fn into_parts(self) -> (String, Vec<u8>) {
        let data = self
            .decoded
            .unwrap_or_else(|| self.raw_record.compressed_data().to_vec());
        (self.name.into(), data)
    }
}

/// Physical origin retained by an immutable package snapshot.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SourceProvenance {
    /// Logical entries map directly to the authoritative ZIP source.
    ExactZip,
    /// Logical entries were normalized from a nested legacy `Index.zip`.
    LegacyZip,
    /// A modern ZIP was projected to a fixed semantic member set.
    SemanticZip,
    /// A legacy ZIP was projected to a fixed semantic member set.
    LegacySemanticZip,
}

/// A fixed logical-member admission profile applied before ZIP payload decode.
///
/// This unstable integration type lets a format owner select a narrow set of
/// exact normalized logical names whose declared physical shape must be
/// checked before any package entries are materialized. It is intentionally
/// not a caller-extensible path filter.
#[doc(hidden)]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct LogicalEntryLimits {
    profile: LogicalEntryLimitProfile,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
enum LogicalEntryLimitProfile {
    Components,
    Metadata,
    Properties,
}

impl LogicalEntryLimits {
    /// Select only IWA components and materialize no package sidecars.
    pub const SEMANTIC_COMPONENTS: Self = Self {
        profile: LogicalEntryLimitProfile::Components,
    };

    /// iWork's three canonical semantic metadata authorities, each capped at
    /// 64 KiB and required to use a supported ZIP compression method.
    pub const SEMANTIC_METADATA: Self = Self {
        profile: LogicalEntryLimitProfile::Metadata,
    };

    /// Keynote's archive-free metadata authority, capped at 64 KiB and
    /// required to use a supported ZIP compression method. Build history and
    /// document identifier members remain outside this profile.
    pub const SEMANTIC_PROPERTIES: Self = Self {
        profile: LogicalEntryLimitProfile::Properties,
    };

    /// Compatibility alias for the original Pages-specific spelling.
    pub const PAGES_METADATA: Self = Self::SEMANTIC_METADATA;

    const MAX_SEMANTIC_METADATA_BYTES: u64 = 64 * 1024;

    const fn maximum_for(self, logical_name: &[u8]) -> Option<u64> {
        match self.profile {
            LogicalEntryLimitProfile::Components => None,
            LogicalEntryLimitProfile::Metadata => match logical_name {
                b"Metadata/Properties.plist"
                | b"Metadata/BuildVersionHistory.plist"
                | b"Metadata/DocumentIdentifier" => Some(Self::MAX_SEMANTIC_METADATA_BYTES),
                _ => None,
            },
            LogicalEntryLimitProfile::Properties => match logical_name {
                b"Metadata/Properties.plist" => Some(Self::MAX_SEMANTIC_METADATA_BYTES),
                _ => None,
            },
        }
    }

    const fn includes_metadata(self) -> bool {
        matches!(
            self.profile,
            LogicalEntryLimitProfile::Metadata | LogicalEntryLimitProfile::Properties
        )
    }

    const fn selects_metadata_authority(self, logical_name: &[u8]) -> bool {
        match self.profile {
            LogicalEntryLimitProfile::Components => false,
            LogicalEntryLimitProfile::Metadata => is_semantic_metadata_authority(logical_name),
            LogicalEntryLimitProfile::Properties => {
                matches!(logical_name, b"Metadata/Properties.plist")
            },
        }
    }
}

/// The report is deliberately small and allocation-free. It describes the
/// eager physical ZIP reader/census state and temporary normalized-name
/// deduplication storage performed while a catalog is built; the logical
/// [`Entry`] contents are charged separately by callers that retain them.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct CatalogStorageRequirements {
    retained_bytes: usize,
    traversal_bytes: usize,
    allocations: usize,
}

/// Allocation and traversal facts for the preparation phase of one physical
/// ZIP reassembly.
///
/// The report excludes the caller's borrowed source bytes and the final ZIP
/// output. It includes the second physical ZIP reader opened by preparation,
/// the mutation and insertion indexes that are retained while the plan is
/// assembled, and the borrowed replacement/name bytes traversed while those
/// indexes are validated. A caller can therefore charge this report before
/// calling a `prepare_reassembly*` method; execution has a separate exact
/// [`ReassemblyExecutionRequirements`] report.
#[doc(hidden)]
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct ReassemblyPreparationRequirements {
    physical_entries: usize,
    edits: usize,
    deletions: usize,
    insertions: usize,
    retained_bytes: usize,
    traversal_bytes: usize,
    allocations: usize,
}

impl ReassemblyPreparationRequirements {
    /// Number of physical source ZIP records reopened during preparation.
    #[must_use]
    pub const fn physical_entries(self) -> usize {
        self.physical_entries
    }

    /// Number of replacement requests validated by preparation.
    #[must_use]
    pub const fn edits(self) -> usize {
        self.edits
    }

    /// Number of deletion requests validated by preparation.
    #[must_use]
    pub const fn deletions(self) -> usize {
        self.deletions
    }

    /// Number of insertion requests validated by preparation.
    #[must_use]
    pub const fn insertions(self) -> usize {
        self.insertions
    }

    /// Heap bytes retained or staged before the prepared plan is returned.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Bytes traversed by the preparation phase.
    #[must_use]
    pub const fn traversal_bytes(self) -> usize {
        self.traversal_bytes
    }

    /// Fallible logical allocation events represented by preparation.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

impl CatalogStorageRequirements {
    /// Heap bytes retained or staged by the physical catalog census.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Bytes inspected while building the physical catalog census.
    #[must_use]
    pub const fn traversal_bytes(self) -> usize {
        self.traversal_bytes
    }

    /// Logical allocation events represented by the census.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    pub(crate) const fn from_parts(
        retained_bytes: usize,
        traversal_bytes: usize,
        allocations: usize,
    ) -> Self {
        Self {
            retained_bytes,
            traversal_bytes,
            allocations,
        }
    }

    pub(crate) fn add(self, other: Self) -> Result<Self> {
        Ok(Self {
            retained_bytes: self
                .retained_bytes
                .checked_add(other.retained_bytes)
                .ok_or_else(|| {
                    Error::InvalidBundle("catalog retained bytes overflow".to_owned())
                })?,
            traversal_bytes: self
                .traversal_bytes
                .checked_add(other.traversal_bytes)
                .ok_or_else(|| {
                    Error::InvalidBundle("catalog traversal bytes overflow".to_owned())
                })?,
            allocations: self
                .allocations
                .checked_add(other.allocations)
                .ok_or_else(|| {
                    Error::InvalidBundle("catalog allocation count overflow".to_owned())
                })?,
        })
    }

    pub(crate) fn add_owned(self, bytes: usize, allocations: usize) -> Result<Self> {
        self.add(Self {
            retained_bytes: bytes,
            traversal_bytes: bytes,
            allocations,
        })
    }
}

#[derive(Debug)]
pub struct Catalog {
    entries: Vec<Entry>,
    source: SharedBytes,
    source_total_uncompressed: u64,
    source_is_exact: bool,
    semantic_profile: Option<LogicalEntryLimitProfile>,
    legacy_outer_prefix: Option<Box<[u8]>>,
    physical_storage: CatalogStorageRequirements,
}

/// One exact canonical iWork metadata member selected from raw ZIP
/// provenance.
#[doc(hidden)]
#[derive(Debug, Clone, Copy)]
pub struct PackageMetadataEntry<'a> {
    data: &'a [u8],
    opaque: bool,
}

impl<'a> PackageMetadataEntry<'a> {
    /// Borrow the selected member payload.
    #[must_use]
    pub const fn data(self) -> &'a [u8] {
        self.data
    }

    /// Whether the selected authority uses unsupported compression.
    #[must_use]
    pub const fn is_opaque(self) -> bool {
        self.opaque
    }
}

/// The fixed three-member iWork metadata projection selected from exact raw
/// ZIP authority names.
#[doc(hidden)]
#[derive(Debug, Clone, Copy, Default)]
pub struct PackageMetadataSidecars<'a> {
    properties: Option<PackageMetadataEntry<'a>>,
    build_version_history: Option<PackageMetadataEntry<'a>>,
    document_identifier: Option<PackageMetadataEntry<'a>>,
}

impl<'a> PackageMetadataSidecars<'a> {
    /// Borrow exact `Metadata/Properties.plist`, if present.
    #[must_use]
    pub const fn properties_plist(self) -> Option<PackageMetadataEntry<'a>> {
        self.properties
    }

    /// Borrow exact `Metadata/BuildVersionHistory.plist`, if present.
    #[must_use]
    pub const fn build_version_history_plist(self) -> Option<PackageMetadataEntry<'a>> {
        self.build_version_history
    }

    /// Borrow exact `Metadata/DocumentIdentifier`, if present.
    #[must_use]
    pub const fn document_identifier(self) -> Option<PackageMetadataEntry<'a>> {
        self.document_identifier
    }
}

impl Catalog {
    /// Select iWork's exact raw metadata authorities from the retained package.
    ///
    /// Flat packages require byte-for-byte central names. Legacy packages may
    /// remove only the one explicit raw outer prefix that led to `Index.zip`.
    #[doc(hidden)]
    pub fn __semantic_metadata_sidecars(&self) -> Result<PackageMetadataSidecars<'_>> {
        let mut selected = PackageMetadataSidecars::default();
        for entry in &self.entries {
            let raw_name = entry.raw_name();
            let logical_name = match self.legacy_outer_prefix.as_deref() {
                Some(prefix) => raw_name.strip_prefix(prefix),
                None => Some(raw_name),
            };
            let Some(logical_name) = logical_name else {
                continue;
            };
            let authority = match logical_name {
                b"Metadata/Properties.plist" => Some("Metadata/Properties.plist"),
                b"Metadata/BuildVersionHistory.plist" => Some("Metadata/BuildVersionHistory.plist"),
                b"Metadata/DocumentIdentifier" => Some("Metadata/DocumentIdentifier"),
                _ => None,
            };
            let Some(authority) = authority else {
                continue;
            };
            if entry.metadata().local().name() != entry.metadata().central().name() {
                return Err(Error::InvalidBundle(format!(
                    "canonical logical entry {authority} has mismatched local and central names"
                )));
            }
            if entry.metadata().local().compression_method()
                != entry.metadata().central().compression_method()
            {
                return Err(Error::InvalidBundle(format!(
                    "canonical logical entry {authority} has mismatched local and central compression methods"
                )));
            }
            if entry.metadata().local().flags() != entry.metadata().central().flags() {
                return Err(Error::InvalidBundle(format!(
                    "canonical logical entry {authority} has mismatched local and central flags"
                )));
            }
            let value = PackageMetadataEntry {
                data: entry.data(),
                opaque: entry.is_opaque(),
            };
            match logical_name {
                b"Metadata/Properties.plist" => selected.properties = Some(value),
                b"Metadata/BuildVersionHistory.plist" => {
                    selected.build_version_history = Some(value);
                },
                b"Metadata/DocumentIdentifier" => selected.document_identifier = Some(value),
                _ => {},
            }
        }
        Ok(selected)
    }

    /// Compatibility alias for the original Pages-specific spelling.
    #[doc(hidden)]
    pub fn __pages_metadata_sidecars(&self) -> Result<PackageMetadataSidecars<'_>> {
        self.__semantic_metadata_sidecars()
    }

    pub(crate) const fn has_semantic_profile(&self) -> bool {
        self.semantic_profile.is_some()
    }

    /// Parse a package under caller-selected physical limits.
    ///
    /// A legacy package containing `.../Index.zip` is flattened into the
    /// modern entry order used by the mutable facade: nested IWA members are
    /// emitted first, followed by outer entries with the legacy prefix
    /// removed. The nested archive must contain only IWA members.
    ///
    /// # Errors
    ///
    /// Returns an error when the ZIP envelope, nested index, duplicate entry,
    /// or configured physical limit is invalid.
    pub fn from_bytes(bytes: &[u8], limits: Limits) -> Result<Self> {
        Self::from_bytes_with_optional_logical_entry_limits(bytes, limits, None)
    }

    /// Parse borrowed package bytes while applying a fixed logical-member
    /// profile before any ZIP payload is decoded.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Self::from_bytes`], plus a
    /// refusal when a selected logical authority has unsupported compression
    /// or exceeds its declared uncompressed-size ceiling.
    #[doc(hidden)]
    pub fn __from_bytes_with_logical_entry_limits(
        bytes: &[u8],
        limits: Limits,
        logical_entry_limits: LogicalEntryLimits,
    ) -> Result<Self> {
        Self::from_bytes_with_optional_logical_entry_limits(
            bytes,
            limits,
            Some(logical_entry_limits),
        )
    }

    fn from_bytes_with_optional_logical_entry_limits(
        bytes: &[u8],
        limits: Limits,
        logical_entry_limits: Option<LogicalEntryLimits>,
    ) -> Result<Self> {
        let checked_limits = limits.validate()?;
        let input_size = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("borrowed ZIP input length does not fit u64".to_owned())
        })?;
        checked_limits.check_input_size(input_size, "borrowed ZIP input")?;
        let mut source_bytes = Vec::new();
        source_bytes
            .try_reserve_exact(bytes.len())
            .map_err(|_error| Error::Allocation {
                resource: "borrowed ZIP source bytes",
                amount: bytes.len(),
            })?;
        source_bytes.extend_from_slice(bytes);
        let shared_source: Arc<[u8]> = source_bytes.into();
        Self::from_source_with_checked_limits(
            SharedBytes::from_shared_slice(shared_source),
            checked_limits,
            logical_entry_limits,
        )
    }

    /// Parse an immutable, already-owned package source under caller-selected
    /// physical limits.
    ///
    /// The catalog retains the supplied [`Arc`] allocation for preserve-mode
    /// writes and does not copy the source bytes. A legacy package containing
    /// `.../Index.zip` is flattened into the modern entry order used by the
    /// mutable facade: nested IWA members are emitted first, followed by outer
    /// entries with the legacy prefix removed. The nested archive must contain
    /// only IWA members.
    ///
    /// # Errors
    ///
    /// Returns an error when the ZIP envelope, nested index, duplicate entry,
    /// or configured physical limit is invalid.
    pub fn from_shared_bytes(source: Arc<[u8]>, limits: Limits) -> Result<Self> {
        Self::from_shared_bytes_with_optional_logical_entry_limits(source, limits, None)
    }

    /// Parse an owned package vector without copying its payload allocation.
    ///
    /// # Errors
    ///
    /// Returns an error when the ZIP envelope or a configured physical limit
    /// is invalid.
    pub(crate) fn from_owned_bytes_with_limits(source: Vec<u8>, limits: Limits) -> Result<Self> {
        let checked_limits = limits.validate()?;
        Self::from_source_with_checked_limits(
            SharedBytes::from_owned_vec(source),
            checked_limits,
            None,
        )
    }

    /// Parse an immutable source owner without copying package bytes.
    ///
    /// # Errors
    ///
    /// Returns an error when the ZIP envelope or a configured physical limit
    /// is invalid.
    pub(crate) fn from_source_owner_with_limits(
        source: SharedBytes,
        limits: Limits,
    ) -> Result<Self> {
        let checked_limits = limits.validate()?;
        Self::from_source_with_checked_limits(source, checked_limits, None)
    }

    /// Parse shared package bytes while applying a fixed logical-member
    /// profile before any ZIP payload is decoded.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Self::from_shared_bytes`],
    /// plus a refusal when a selected logical authority has unsupported
    /// compression or exceeds its declared uncompressed-size ceiling.
    #[doc(hidden)]
    pub fn __from_shared_bytes_with_logical_entry_limits(
        source: Arc<[u8]>,
        limits: Limits,
        logical_entry_limits: LogicalEntryLimits,
    ) -> Result<Self> {
        Self::from_shared_bytes_with_optional_logical_entry_limits(
            source,
            limits,
            Some(logical_entry_limits),
        )
    }

    fn from_shared_bytes_with_optional_logical_entry_limits(
        source: Arc<[u8]>,
        limits: Limits,
        logical_entry_limits: Option<LogicalEntryLimits>,
    ) -> Result<Self> {
        let checked_limits = limits.validate()?;
        Self::from_source_with_checked_limits(
            SharedBytes::from_shared_slice(source),
            checked_limits,
            logical_entry_limits,
        )
    }

    /// Parse a package from an immutable positional source under caller-
    /// selected physical limits.
    ///
    /// The source is read only after its length has passed the input ceiling,
    /// so a rejected source cannot trigger an unbounded allocation. The
    /// source version is checked again before the snapshot is parsed.
    ///
    /// # Errors
    ///
    /// Returns an error when the source cannot be read, changes during the
    /// snapshot, exceeds the physical limits, or is not a valid package.
    pub fn from_read_at(source: &dyn ReadAt, limits: Limits) -> Result<Self> {
        let checked_limits = limits.validate()?;
        let source_bytes = read_source(source, checked_limits)?;
        Self::from_source_with_checked_limits(
            SharedBytes::from_shared_slice(source_bytes),
            checked_limits,
            None,
        )
    }

    fn from_source_with_checked_limits(
        source: SharedBytes,
        checked_limits: Limits,
        logical_entry_limits: Option<LogicalEntryLimits>,
    ) -> Result<Self> {
        let archive = ZipArchive::new_with_limits(source.as_ref(), checked_limits)?;
        let mut physical_storage = archive.storage_requirements()?;
        if crate::zip::is_encrypted(&archive) {
            return Err(Error::Encrypted);
        }
        let source_total_uncompressed = archive.directory_index_report()?.expanded_bytes;

        let semantic_profile = logical_entry_limits.map(|limits| limits.profile);
        if semantic_profile.is_some() {
            reject_semantic_aliases(&archive)?;
        }
        let (has_direct_iwa, nested_name) = if semantic_profile.is_some() {
            let has_direct = archive
                .physical_entries()
                .any(|entry| semantic_iwa_name(entry).is_some());
            (has_direct, semantic_nested_index_name(&archive)?)
        } else {
            (
                archive.file_names().any(crate::zip::is_iwa_name),
                crate::zip::nested_index_name(&archive)?,
            )
        };
        if has_direct_iwa && nested_name.is_some() {
            return Err(Error::InvalidBundle(
                "iWork package mixes direct IWA members with a legacy Index.zip".to_owned(),
            ));
        }
        if let Some(logical_entry_limits) = logical_entry_limits {
            if let Some(index_name) = nested_name.as_deref() {
                preflight_legacy_outer_logical_entries(&archive, index_name, logical_entry_limits)?;
            } else {
                preflight_flat_logical_entries(&archive, logical_entry_limits)?;
            }
        }
        let (entries, source_is_exact, legacy_outer_prefix) = if has_direct_iwa {
            let (entries, entry_storage) = if semantic_profile.is_some() {
                collect_semantic_flat(&archive, &source, logical_entry_limits)?
            } else {
                collect_flat(&archive, &source)?
            };
            physical_storage = physical_storage.add(entry_storage)?;
            (entries, semantic_profile.is_none(), None)
        } else if let Some(index_name) = nested_name {
            let prefix: Box<[u8]> = legacy_raw_outer_prefix(&archive, &index_name)?.into();
            physical_storage =
                physical_storage.add_owned(prefix.len(), usize::from(!prefix.is_empty()))?;
            let (entries, nested_storage) = if semantic_profile.is_some() {
                collect_semantic_legacy(
                    &archive,
                    &index_name,
                    checked_limits,
                    &source,
                    &prefix,
                    logical_entry_limits,
                )?
            } else {
                collect_legacy(&archive, &index_name, checked_limits, &source)?
            };
            physical_storage = physical_storage.add(nested_storage)?;
            (entries, false, Some(prefix))
        } else {
            let (entries, entry_storage) = if semantic_profile.is_some() {
                collect_semantic_flat(&archive, &source, logical_entry_limits)?
            } else {
                collect_flat(&archive, &source)?
            };
            physical_storage = physical_storage.add(entry_storage)?;
            (entries, semantic_profile.is_none(), None)
        };
        Ok(Catalog {
            entries,
            source,
            source_total_uncompressed,
            source_is_exact,
            semantic_profile,
            legacy_outer_prefix,
            physical_storage,
        })
    }

    /// Return the number of extracted entries.
    #[must_use]
    pub fn len(&self) -> usize {
        self.entries.len()
    }

    /// Return whether no entries were extracted.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    /// Clone the immutable source handle without copying its bytes.
    ///
    /// The handle is useful to a higher-level package owner that wants to
    /// retain an exact preserve-mode no-op path while it builds its own
    /// semantic entry index.
    #[must_use]
    pub fn shared_source(&self) -> Arc<[u8]> {
        self.source
            .shared_slice()
            .unwrap_or_else(|| Arc::<[u8]>::from(self.source.as_slice()))
    }

    /// Clone the exact immutable source owner without copying package bytes.
    #[must_use]
    pub(crate) fn source_owner(&self) -> SharedBytes {
        self.source.clone()
    }

    /// Borrow the authoritative immutable source bytes.
    ///
    /// This view is allocation-free and remains valid for the lifetime of the
    /// catalog. Higher-level format facades should not expose it as semantic
    /// document state.
    #[must_use]
    pub fn source_bytes(&self) -> &[u8] {
        self.source.as_slice()
    }

    /// Return the physical ZIP census admitted while this catalog was built.
    ///
    /// The report includes eager reader maps/order/layout storage, owned
    /// physical-entry names, local and central header-box payloads,
    /// central-order storage, temporary catalog-name deduplication, and nested
    /// `Index.zip` state. Logical entry payloads are exposed through [`Entry`]
    /// and remain the responsibility of the retaining format owner. This is a
    /// post-construction census: callers may use it to admit a candidate only
    /// after proving that the candidate has the same physical shape and hence
    /// cannot require more source-side storage than this report describes.
    #[must_use]
    pub const fn storage_requirements(&self) -> CatalogStorageRequirements {
        self.physical_storage
    }

    /// Census the allocations performed by reassembly preparation without
    /// opening a second eager ZIP reader or allocating mutation indexes.
    ///
    /// This is the pre-admission half of the `prepare_reassembly*` family.
    /// The returned report covers the second physical reader and every
    /// request-index collection that preparation retains. The final ZIP
    /// output and local-offset workspace remain in
    /// [`PreparedReassembly::execution_requirements`].
    #[doc(hidden)]
    pub(crate) fn __reassembly_preparation_requirements<'data>(
        &self,
        insertions: &[EntryInsertion<'data>],
        edits: &[EntryEdit<'data>],
        deleted_names: &[&'data str],
        limits: Limits,
    ) -> Result<ReassemblyPreparationRequirements> {
        let checked_limits = limits.validate()?;
        let source_size = u64::try_from(self.source.len()).map_err(|_error| {
            Error::InvalidBundle("catalog source length does not fit u64".to_owned())
        })?;
        checked_limits.check_input_size(source_size, "catalog source")?;

        let mut requirements = ReassemblyPreparationRequirements {
            edits: edits.len(),
            deletions: deleted_names.len(),
            insertions: insertions.len(),
            ..ReassemblyPreparationRequirements::default()
        };
        validate_reassembly_request_shape(self, insertions, edits, deleted_names, checked_limits)?;

        if insertions.is_empty() && edits.is_empty() && deleted_names.is_empty() {
            self.check_source_total(checked_limits)?;
            checked_limits.check_output_size(source_size)?;
            return Ok(requirements);
        }

        let identical = insertions.is_empty()
            && deleted_names.is_empty()
            && !edits.is_empty()
            && identical_edits_are_noop_without_allocation(&self.entries, edits, checked_limits)?;
        if identical {
            // The legacy no-op path still validates duplicate edit names with
            // one bounded HashSet before it returns its empty prepared plan.
            add_preparation_map(
                &mut requirements,
                edits.len(),
                size_of::<(&'static str, ())>(),
            )?;
            add_request_traversal(&mut requirements, insertions, edits, deleted_names)?;
            return Ok(requirements);
        }
        if !self.source_is_exact {
            return Err(Error::Reassembly(
                "reassembly preparation requires an exact flat ZIP source".to_owned(),
            ));
        }

        let raw_archive = RawZipArchive::from_slice(self.source.as_ref())?;
        let mut physical_entries = 0usize;
        let mut source_metadata = 0u64;
        for result in raw_archive.entries() {
            let entry = result?;
            physical_entries = physical_entries.checked_add(1).ok_or_else(|| {
                Error::Reassembly("ZIP physical entry count overflows usize".to_owned())
            })?;
            if physical_entries > checked_limits.max_entries() {
                return Err(Error::Limit {
                    kind: crate::LimitKind::Entries,
                    observed: u64::try_from(physical_entries).unwrap_or(u64::MAX),
                    maximum: u64::try_from(checked_limits.max_entries()).unwrap_or(u64::MAX),
                });
            }
            // Prove local framing while the raw archive is still borrowed.
            let _ = raw_archive.get_entry(entry.wayfinder())?;
            source_metadata = source_metadata
                .checked_add(entry.metadata_size_hint())
                .and_then(|value| value.checked_add(46))
                .ok_or_else(|| Error::Reassembly("ZIP metadata length overflows u64".to_owned()))?;
        }
        if source_metadata > checked_limits.zip_limits().max_metadata_bytes {
            return Err(Error::Limit {
                kind: crate::LimitKind::MetadataBytes,
                observed: source_metadata,
                maximum: checked_limits.zip_limits().max_metadata_bytes,
            });
        }
        let added_metadata = insertions.iter().try_fold(0u64, |sum, insertion| {
            let name_len = u64::try_from(insertion.name().len()).map_err(|_error| {
                Error::InvalidBundle("inserted member name length does not fit u64".to_owned())
            })?;
            let doubled_name_len = name_len.checked_mul(2).ok_or_else(|| {
                Error::Reassembly("inserted ZIP metadata length overflows u64".to_owned())
            })?;
            sum.checked_add(doubled_name_len).ok_or_else(|| {
                Error::Reassembly("inserted ZIP metadata length overflows u64".to_owned())
            })
        })?;
        let metadata_total = source_metadata.checked_add(added_metadata).ok_or_else(|| {
            Error::Reassembly("reassembled ZIP metadata length overflows u64".to_owned())
        })?;
        if metadata_total > checked_limits.zip_limits().max_metadata_bytes {
            return Err(Error::Limit {
                kind: crate::LimitKind::MetadataBytes,
                observed: metadata_total,
                maximum: checked_limits.zip_limits().max_metadata_bytes,
            });
        }
        requirements.physical_entries = physical_entries;
        let final_physical_entries = physical_entries
            .checked_add(insertions.len())
            .ok_or_else(|| Error::Reassembly("ZIP entry count overflows usize".to_owned()))?;
        if final_physical_entries > checked_limits.max_entries() {
            return Err(Error::Limit {
                kind: crate::LimitKind::Entries,
                observed: u64::try_from(final_physical_entries).unwrap_or(u64::MAX),
                maximum: u64::try_from(checked_limits.max_entries()).unwrap_or(u64::MAX),
            });
        }

        self.check_source_total(checked_limits)?;
        let mut final_total = self.source_total_uncompressed;
        for edit in edits {
            let entry = self
                .entries
                .iter()
                .find(|entry| entry.name() == edit.name());
            let Some(entry) = entry else {
                return Err(Error::Reassembly(format!(
                    "edited member does not exist in the flat catalog: {}",
                    edit.name()
                )));
            };
            final_total = final_total
                .checked_sub(entry.metadata().uncompressed_size())
                .and_then(|value| {
                    u64::try_from(edit.data().len())
                        .ok()
                        .and_then(|data_len| value.checked_add(data_len))
                })
                .ok_or_else(|| {
                    Error::Reassembly("reassembled ZIP total overflows u64".to_owned())
                })?;
        }
        for name in deleted_names {
            let entry = self.entries.iter().find(|entry| entry.name() == *name);
            let Some(entry) = entry else {
                return Err(Error::Reassembly(format!(
                    "deleted member does not exist in the flat catalog: {name}"
                )));
            };
            final_total = final_total
                .checked_sub(entry.metadata().uncompressed_size())
                .ok_or_else(|| {
                    Error::Reassembly("reassembled ZIP total underflows u64".to_owned())
                })?;
        }
        for insertion in insertions {
            final_total = final_total
                .checked_add(u64::try_from(insertion.data().len()).map_err(|_error| {
                    Error::InvalidBundle("inserted member length does not fit u64".to_owned())
                })?)
                .ok_or_else(|| {
                    Error::Reassembly("reassembled ZIP total overflows u64".to_owned())
                })?;
        }
        if final_total > checked_limits.max_total_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::TotalBytes,
                observed: final_total,
                maximum: checked_limits.max_total_bytes(),
            });
        }

        // `physical_storage` is the post-construction census of the same
        // immutable source. It is a shape-proven upper bound for the second
        // ZipArchive opened by preparation and avoids reopening it during this
        // allocation-free census.
        requirements.retained_bytes = self.physical_storage.retained_bytes;
        requirements.traversal_bytes = self.physical_storage.traversal_bytes;
        requirements.allocations = self.physical_storage.allocations;
        if insertions.is_empty() && deleted_names.is_empty() && !edits.is_empty() {
            // The replacement-only path runs the duplicate-name no-op check
            // before `prepare_mutations`, so retain that bounded index too.
            add_preparation_map(
                &mut requirements,
                edits.len(),
                size_of::<(&'static str, ())>(),
            )?;
        }
        add_preparation_map(
            &mut requirements,
            edits.len(),
            size_of::<(&'static str, EntryEdit<'static>)>(),
        )?;
        add_preparation_map(
            &mut requirements,
            deleted_names.len(),
            size_of::<(&'static str, ())>(),
        )?;
        add_preparation_vec(
            &mut requirements,
            edits.len(),
            size_of::<MatchedEdit<'static>>(),
        )?;
        add_preparation_map(
            &mut requirements,
            deleted_names.len(),
            size_of::<(usize, ())>(),
        )?;
        let selected_count = edits
            .len()
            .checked_add(deleted_names.len())
            .ok_or_else(|| {
                Error::Reassembly("mutation selection count overflows usize".to_owned())
            })?;
        add_preparation_map(
            &mut requirements,
            selected_count,
            size_of::<(&'static str, ())>(),
        )?;
        add_preparation_map(
            &mut requirements,
            edits.len(),
            size_of::<(usize, PreparedEdit<'static>)>(),
        )?;
        add_preparation_map(
            &mut requirements,
            insertions.len(),
            size_of::<(&'static str, ())>(),
        )?;
        add_preparation_vec(
            &mut requirements,
            insertions.len(),
            size_of::<PreparedInsertion<'static>>(),
        )?;
        add_request_traversal(&mut requirements, insertions, edits, deleted_names)?;
        Ok(requirements)
    }

    /// Return whether the catalog's logical entries still describe the
    /// original ZIP envelope exactly.
    #[must_use]
    pub const fn source_is_exact(&self) -> bool {
        self.source_is_exact
    }

    /// Return the physical origin of this logical package snapshot.
    #[must_use]
    pub const fn source_provenance(&self) -> SourceProvenance {
        if self.semantic_profile.is_some() && self.legacy_outer_prefix.is_some() {
            SourceProvenance::LegacySemanticZip
        } else if self.semantic_profile.is_some() {
            SourceProvenance::SemanticZip
        } else if self.source_is_exact {
            SourceProvenance::ExactZip
        } else {
            SourceProvenance::LegacyZip
        }
    }

    /// Borrow entries in their preserved source order.
    pub fn iter(&self) -> impl Iterator<Item = &Entry> {
        self.entries.iter()
    }

    fn requires_explicit_patch_policy(&self) -> bool {
        self.entries.iter().any(|entry| {
            entry.is_opaque()
                || is_signature_like_name(entry.name().as_bytes())
                || is_signature_like_name(entry.raw_name())
        })
    }

    /// Write the original ZIP bytes without rebuilding or normalizing any
    /// member, central record, archive comment, or opaque entry.
    ///
    /// This is the preserve-mode no-op path. Catalog has no mutating
    /// operations in this bounded slice, so the source remains authoritative.
    ///
    /// # Errors
    ///
    /// Returns an error before writing when the source exceeds the output
    /// ceiling, or when the caller-provided sink rejects the source bytes.
    #[inline]
    pub fn write_to<W: Write>(&self, mut sink: W, limits: Limits) -> Result<()> {
        // Limits has private fields and validates every construction/update.
        // This output path only needs to admit the artifact's actual size.
        limits.check_output_size(self.source.len() as u64)?;
        sink.write_all(&self.source)?;
        Ok(())
    }

    /// Return an exact byte-for-byte copy of the source ZIP.
    ///
    /// # Errors
    ///
    /// Returns an error before allocation when the source exceeds the output
    /// ceiling, or if the source copy cannot be allocated.
    #[inline]
    pub fn to_bytes(&self, limits: Limits) -> Result<Vec<u8>> {
        // Limits has private fields and validates every construction/update.
        // This output path only needs to admit the artifact's actual size.
        limits.check_output_size(self.source.len() as u64)?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(self.source.len())
            .map_err(|_error| Error::Allocation {
                resource: "catalog source bytes",
                amount: self.source.len(),
            })?;
        bytes.extend_from_slice(&self.source);
        Ok(bytes)
    }

    /// Reassemble a flat package after replacing existing decoded member
    /// payloads.
    ///
    /// This is a deliberately narrow physical-fidelity transaction:
    /// directory and member order, raw names, local and central extra fields,
    /// comments, attributes, archive comments, and untouched compressed data
    /// are retained. Only CRCs, sizes, local offsets, and the central-directory
    /// offset are changed when required by an edit. Store and Deflate members
    /// are supported; unsupported compression methods may remain opaque but
    /// cannot be selected for editing. Legacy nested `Index.zip` catalogs and
    /// ZIP64 layouts are rejected for edits rather than silently normalized.
    ///
    /// All validation and replacement compression completes before the output
    /// buffer is allocated. The complete output is bounded by
    /// [`Limits::max_input_bytes`], then returned as one committed artifact.
    /// An empty edit list uses the existing exact source path, including for
    /// legacy catalogs. A nonempty edit list whose decoded payloads all match
    /// the current entries uses that exact source path as well.
    ///
    /// # Errors
    ///
    /// Returns an error when an edit is ambiguous, exceeds a physical limit,
    /// selects an unsupported method, or the source layout cannot be safely
    /// patched without losing physical metadata.
    pub fn reassemble_to_bytes(&self, edits: &[EntryEdit<'_>], limits: Limits) -> Result<Vec<u8>> {
        self.reassemble_with_changes_to_bytes(&[], edits, &[], limits)
    }

    /// Reassemble a flat package after appending or injecting new stored
    /// members.
    ///
    /// Insertions are validated as a distinct operation. They cannot replace
    /// an existing member, and an insertion name that is already present (or
    /// appears more than once in the request) is rejected. The resulting local
    /// record is injected at the requested logical position while its central
    /// record is appended after the preserved central-directory records.
    ///
    /// # Errors
    ///
    /// Returns an error when an insertion name or position is invalid, a name
    /// is ambiguous, a physical/resource limit is exceeded, or the source
    /// layout cannot be safely patched.
    pub fn reassemble_with_insertions_to_bytes(
        &self,
        insertions: &[EntryInsertion<'_>],
        limits: Limits,
    ) -> Result<Vec<u8>> {
        self.reassemble_with_changes_to_bytes(insertions, &[], &[], limits)
    }

    /// Reassemble a flat package after applying insertions, replacements, and
    /// deletions as one bounded physical transaction.
    ///
    /// Insertions are positioned relative to the original logical member
    /// sequence. Existing local records are copied in source order and
    /// existing central records retain their source order and metadata; only
    /// the ZIP offsets, counts, and required edited payload fields change.
    /// The candidate is parsed and checked before this method returns.
    ///
    /// # Errors
    ///
    /// Returns an error when any request is ambiguous or unsupported, a
    /// physical/resource limit is exceeded, or candidate verification fails.
    pub fn reassemble_with_changes_to_bytes(
        &self,
        insertions: &[EntryInsertion<'_>],
        edits: &[EntryEdit<'_>],
        deleted_names: &[&str],
        limits: Limits,
    ) -> Result<Vec<u8>> {
        let prepared =
            self.prepare_reassembly_with_changes(insertions, edits, deleted_names, limits)?;
        let execution_limits = prepared.execution_requirements().exact_limits();
        prepared.execute(execution_limits)
    }

    /// Reassemble a flat package into a reversible, exact-source patch.
    ///
    /// The patch retains the complete immutable source and target ZIP
    /// artifacts. It can be applied to an independently allocated copy of the
    /// exact source and inverted without re-running semantic or physical
    /// selection. Store and Deflate members follow the same preservation and
    /// refusal rules as [`Self::reassemble_to_bytes`].
    ///
    /// # Errors
    ///
    /// Returns [`ReassemblyPatchError::Archive`] for bounded reassembly and
    /// allocation failures, or
    /// [`ReassemblyPatchError::SignedSourceRequiresExplicitPolicy`] when the
    /// source has signature-like or opaque provenance.
    pub fn reassemble_to_patch(
        &self,
        edits: &[EntryEdit<'_>],
        limits: Limits,
    ) -> std::result::Result<ReassemblyPatch, ReassemblyPatchError> {
        self.reassemble_with_deletions_to_patch(edits, &[], limits)
    }

    /// Reassemble a flat package into a reversible patch after replacing and
    /// deleting existing members.
    ///
    /// A non-empty mutation list is accepted only when this catalog retains an
    /// exact flat ZIP source. Legacy nested `Index.zip`, projected semantic
    /// catalogs, ZIP64 layouts, ambiguous selections, and unsupported selected
    /// compression methods remain typed refusals from the underlying bounded
    /// reassembler.
    ///
    /// # Errors
    ///
    /// Returns [`ReassemblyPatchError::Archive`] for bounded reassembly and
    /// allocation failures, or
    /// [`ReassemblyPatchError::SignedSourceRequiresExplicitPolicy`] when the
    /// source has signature-like or opaque provenance.
    pub fn reassemble_with_deletions_to_patch(
        &self,
        edits: &[EntryEdit<'_>],
        deleted_names: &[&str],
        limits: Limits,
    ) -> std::result::Result<ReassemblyPatch, ReassemblyPatchError> {
        if edits.is_empty() && deleted_names.is_empty() {
            let checked_limits = limits.validate()?;
            let source_size = u64::try_from(self.source.len()).map_err(|_error| {
                Error::InvalidBundle("catalog source length does not fit u64".to_owned())
            })?;
            checked_limits.check_input_size(source_size, "catalog source")?;
            checked_limits.check_output_size(source_size)?;
            let source = self.source.clone();
            return Ok(ReassemblyPatch::new(source.clone(), source));
        }
        if self.requires_explicit_patch_policy() {
            return Err(ReassemblyPatchError::SignedSourceRequiresExplicitPolicy);
        }
        let target = self
            .reassemble_with_deletions_to_bytes(edits, deleted_names, limits)
            .map_err(ReassemblyPatchError::Archive)?;
        // The bounded reassembler already owns this complete target `Vec`.
        // Keep that payload allocation behind `SharedBytes` instead of using
        // an infallible `Vec`-to-`Arc<[u8]>` conversion that would copy it.
        Ok(ReassemblyPatch::new(
            self.source.clone(),
            SharedBytes::from_owned_vec(target),
        ))
    }

    /// Prepare a replacement-only transaction without allocating its final
    /// ZIP output. This is the convenience form of
    /// [`Self::prepare_reassembly_with_deletions`].
    pub fn prepare_reassembly<'source>(
        &'source self,
        edits: &'source [EntryEdit<'source>],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.prepare_reassembly_with_changes(&[], edits, &[], limits)
    }

    /// Prepare an insertion-only transaction without allocating its final ZIP
    /// output.
    pub fn prepare_reassembly_with_insertions<'source>(
        &'source self,
        insertions: &'source [EntryInsertion<'source>],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.prepare_reassembly_with_changes(insertions, &[], &[], limits)
    }

    /// Reassemble a flat package after replacing and deleting existing
    /// normalized members.
    ///
    /// Deletion names use the same exact normalized-name lookup as
    /// [`EntryEdit`]. Every edited or deleted name must select exactly one
    /// existing non-directory member, names may not be repeated, and one
    /// member cannot be both edited and deleted. Deleting an opaque member is
    /// supported because its payload is never decoded; editing one remains an
    /// error. A nonempty edit list whose decoded payloads all match the
    /// current entries is also an exact source no-op when no deletion is
    /// requested.
    ///
    /// Retained members keep their source order, raw local and central names,
    /// header metadata, comments, and compressed bytes. Only edited payload
    /// fields, retained local-header offsets, and the central-directory and
    /// end-of-central-directory summaries are changed. Legacy normalized
    /// catalogs and ZIP64 layouts are rejected whenever either mutation list
    /// is non-empty. Empty edit and deletion lists return the exact source
    /// bytes, including for legacy catalogs.
    ///
    /// # Errors
    ///
    /// Returns an error when selection is missing or ambiguous, an edit
    /// selects an opaque member, a physical/resource limit is exceeded, or
    /// the source layout cannot be patched without losing metadata.
    pub fn reassemble_with_deletions_to_bytes(
        &self,
        edits: &[EntryEdit<'_>],
        deleted_names: &[&str],
        limits: Limits,
    ) -> Result<Vec<u8>> {
        self.reassemble_with_changes_to_bytes(&[], edits, deleted_names, limits)
    }

    /// Prepare a replacement/deletion transaction without allocating the
    /// final ZIP or any compressed replacement buffers.
    ///
    /// The returned plan borrows this catalog and the caller's edit payloads.
    /// It performs the same exact selection, physical-layout, total-size, and
    /// replacement-compression validation as the one-shot reassembler. Deflate
    /// is measured through a counting sink, so the plan can report the exact
    /// final ZIP size before execution reserves its output buffer.
    ///
    /// # Errors
    ///
    /// Returns the same validation and physical-limit errors as
    /// [`Self::reassemble_with_deletions_to_bytes`].
    pub fn prepare_reassembly_with_deletions<'source>(
        &'source self,
        edits: &'source [EntryEdit<'source>],
        deleted_names: &'source [&'source str],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.prepare_reassembly_with_changes(&[], edits, deleted_names, limits)
    }

    /// Prepare a transaction containing new-member insertions, replacements,
    /// and deletions without allocating the final ZIP output.
    ///
    /// All request names, positions, source selections, compression output,
    /// member and aggregate sizes, physical ZIP shape, and final output
    /// offsets are checked before a caller can execute the returned plan.
    /// Insertions are sorted by source position in the plan; ties retain their
    /// request order, making local injection deterministic without depending
    /// on hash-map iteration.
    pub fn prepare_reassembly_with_changes<'source>(
        &'source self,
        insertions: &'source [EntryInsertion<'source>],
        edits: &'source [EntryEdit<'source>],
        deleted_names: &'source [&'source str],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        let checked_limits = limits.validate()?;
        let source_size = u64::try_from(self.source.len()).map_err(|_error| {
            Error::InvalidBundle("catalog source length does not fit u64".to_owned())
        })?;
        checked_limits.check_input_size(source_size, "catalog source")?;

        if insertions.is_empty() && edits.is_empty() && deleted_names.is_empty() {
            self.check_source_total(checked_limits)?;
            checked_limits.check_output_size(source_size)?;
            return Ok(PreparedReassembly {
                source: self.source.as_ref(),
                archive: None,
                shape: None,
                prepared: HashMap::new(),
                deleted: HashSet::new(),
                insertions: Vec::new(),
                limits: checked_limits,
                output_size: self.source.len(),
                requirements: reassembly_execution_requirements(self.source.len(), 0, true)?,
            });
        }

        if insertions.is_empty()
            && deleted_names.is_empty()
            && !edits.is_empty()
            && identical_edits_are_noop(&self.entries, edits, checked_limits)?
        {
            self.check_source_total(checked_limits)?;
            checked_limits.check_output_size(source_size)?;
            return Ok(PreparedReassembly {
                source: self.source.as_ref(),
                archive: None,
                shape: None,
                prepared: HashMap::new(),
                deleted: HashSet::new(),
                insertions: Vec::new(),
                limits: checked_limits,
                output_size: self.source.len(),
                requirements: reassembly_execution_requirements(self.source.len(), 0, true)?,
            });
        }
        if !self.source_is_exact {
            let reason = if self.semantic_profile.is_some() {
                "semantic catalogs have a projected logical entry set"
            } else {
                "legacy nested Index.zip catalogs have normalized logical entries"
            };
            return Err(Error::Reassembly(reason.to_owned()));
        }

        let archive = ZipArchive::new_with_limits(self.source.as_ref(), checked_limits)?;
        let shape = validate_reassembly_shape(&archive)?;
        let (prepared, deleted) =
            prepare_mutations(&archive, edits, deleted_names, checked_limits)?;
        let (insertions, insertion_total) =
            prepare_insertions(&archive, insertions, checked_limits)?;
        let output_size = reassembled_output_size(&archive, &prepared, &deleted, &insertions)?;
        checked_limits.check_output_size(output_size)?;
        let output_len = usize::try_from(output_size).map_err(|_error| {
            Error::InvalidBundle("reassembled ZIP length does not fit usize".to_owned())
        })?;
        let physical_count = archive.physical_entries().count();
        validate_inserted_output_shape(&archive, &prepared, &deleted, &insertions, output_size)?;
        let existing_total = self.source_total_uncompressed;
        let deleted_bytes = deleted
            .iter()
            .filter_map(|index| archive.physical_entry(*index))
            .try_fold(0_u64, |sum, physical| {
                sum.checked_add(physical.uncompressed_size())
                    .ok_or_else(|| Error::Reassembly("deleted ZIP bytes overflow u64".to_owned()))
            })?;
        let edited_old = prepared.iter().try_fold(0_u64, |sum, (index, _edit)| {
            archive.physical_entry(*index).map_or(Ok(sum), |physical| {
                sum.checked_add(physical.uncompressed_size())
                    .ok_or_else(|| Error::Reassembly("edited ZIP bytes overflow u64".to_owned()))
            })
        })?;
        let edited_new = prepared.values().try_fold(0_u64, |sum, edit| {
            sum.checked_add(edit.uncompressed_size)
                .ok_or_else(|| Error::Reassembly("edited ZIP bytes overflow u64".to_owned()))
        })?;
        let final_total = existing_total
            .checked_sub(deleted_bytes)
            .and_then(|value| value.checked_sub(edited_old))
            .and_then(|value| value.checked_add(edited_new))
            .and_then(|value| value.checked_add(insertion_total))
            .ok_or_else(|| {
                Error::Reassembly("reassembled ZIP total size overflows u64".to_owned())
            })?;
        if final_total > checked_limits.max_total_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::TotalBytes,
                observed: final_total,
                maximum: checked_limits.max_total_bytes(),
            });
        }
        let insertion_count = insertions.len();
        let offset_count = physical_count.checked_add(insertion_count).ok_or_else(|| {
            Error::Reassembly("reassembled ZIP offset count overflows".to_owned())
        })?;
        Ok(PreparedReassembly {
            source: self.source.as_ref(),
            archive: Some(archive),
            shape: Some(shape),
            prepared,
            deleted,
            insertions,
            limits: checked_limits,
            output_size: output_len,
            requirements: reassembly_execution_requirements(output_len, offset_count, false)?,
        })
    }

    fn check_source_total(&self, limits: Limits) -> Result<()> {
        if self.source_total_uncompressed > limits.max_total_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::TotalBytes,
                observed: self.source_total_uncompressed,
                maximum: limits.max_total_bytes(),
            });
        }
        Ok(())
    }

    /// Transactionally prepare an edited package and write its committed ZIP
    /// artifact to a caller-owned sink.
    ///
    /// The complete artifact is materialized and validated before the sink is
    /// touched. A sink can still fail while accepting bytes; callers that need
    /// filesystem atomicity should use their own atomic replacement boundary.
    ///
    /// # Errors
    ///
    /// Returns the same validation, allocation, and sink errors as
    /// [`Self::reassemble_to_bytes`].
    pub fn write_reassembled_to<W: Write>(
        &self,
        edits: &[EntryEdit<'_>],
        sink: W,
        limits: Limits,
    ) -> Result<()> {
        self.write_reassembled_with_changes_to(&[], edits, &[], sink, limits)
    }

    /// Materialize one insertion/replacement/deletion transaction before
    /// touching the caller-owned sink.
    pub fn write_reassembled_with_changes_to<W: Write>(
        &self,
        insertions: &[EntryInsertion<'_>],
        edits: &[EntryEdit<'_>],
        deleted_names: &[&str],
        mut sink: W,
        limits: Limits,
    ) -> Result<()> {
        if insertions.is_empty() && edits.is_empty() && deleted_names.is_empty() {
            let checked_limits = limits.validate()?;
            let source_size = u64::try_from(self.source.len()).map_err(|_error| {
                Error::InvalidBundle("catalog source length does not fit u64".to_owned())
            })?;
            checked_limits.check_input_size(source_size, "catalog source")?;
            self.check_source_total(checked_limits)?;
            checked_limits.check_output_size(source_size)?;
            self.write_to(&mut sink, limits)?;
            return Ok(());
        }
        let bytes =
            self.reassemble_with_changes_to_bytes(insertions, edits, deleted_names, limits)?;
        sink.write_all(&bytes)?;
        Ok(())
    }
}

fn identical_edits_are_noop_without_allocation(
    entries: &[Entry],
    edits: &[EntryEdit<'_>],
    limits: Limits,
) -> Result<bool> {
    let mut identical = true;
    for (index, edit) in edits.iter().copied().enumerate() {
        if edits[..index]
            .iter()
            .any(|previous| previous.name() == edit.name())
        {
            return Err(Error::Reassembly(format!(
                "member is edited more than once: {}",
                edit.name()
            )));
        }
        let entry = entries
            .iter()
            .find(|entry| entry.name() == edit.name())
            .ok_or_else(|| {
                Error::Reassembly(format!(
                    "edited member does not exist in the flat catalog: {}",
                    edit.name()
                ))
            })?;
        if entry.is_opaque() {
            return Err(Error::Reassembly(format!(
                "edited member uses unsupported compression method {}: {}",
                entry.metadata().central().compression_method(),
                entry.name()
            )));
        }
        let data_size = u64::try_from(edit.data().len()).map_err(|_error| {
            Error::InvalidBundle("edited member length does not fit u64".to_owned())
        })?;
        if data_size > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: data_size,
                maximum: limits.max_entry_bytes(),
            });
        }
        identical &= entry.data() == edit.data();
    }
    Ok(identical)
}

fn validate_reassembly_request_shape(
    catalog: &Catalog,
    insertions: &[EntryInsertion<'_>],
    edits: &[EntryEdit<'_>],
    deleted_names: &[&str],
    limits: Limits,
) -> Result<()> {
    for (index, edit) in edits.iter().copied().enumerate() {
        if edits[..index]
            .iter()
            .any(|previous| previous.name() == edit.name())
        {
            return Err(Error::Reassembly(format!(
                "member is edited more than once: {}",
                edit.name()
            )));
        }
        if deleted_names.iter().any(|name| *name == edit.name()) {
            return Err(Error::Reassembly(format!(
                "member cannot be both edited and deleted: {}",
                edit.name()
            )));
        }
        let entry = catalog
            .entries
            .iter()
            .find(|entry| entry.name() == edit.name())
            .ok_or_else(|| {
                Error::Reassembly(format!(
                    "edited member does not exist in the flat catalog: {}",
                    edit.name()
                ))
            })?;
        if entry.is_opaque() {
            return Err(Error::Reassembly(format!(
                "edited member uses unsupported compression method {}: {}",
                entry.metadata().central().compression_method(),
                entry.name()
            )));
        }
        let data_size = u64::try_from(edit.data().len()).map_err(|_error| {
            Error::InvalidBundle("edited member length does not fit u64".to_owned())
        })?;
        if data_size > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: data_size,
                maximum: limits.max_entry_bytes(),
            });
        }
    }

    for (index, name) in deleted_names.iter().enumerate() {
        if deleted_names[..index].contains(name) {
            return Err(Error::Reassembly(format!(
                "member is deleted more than once: {name}"
            )));
        }
        if catalog.entries.iter().all(|entry| entry.name() != *name) {
            return Err(Error::Reassembly(format!(
                "deleted member does not exist in the flat catalog: {name}"
            )));
        }
    }

    let logical_count = catalog.entries.len();
    for (index, insertion) in insertions.iter().copied().enumerate() {
        if insertions[..index]
            .iter()
            .any(|previous| previous.name() == insertion.name())
        {
            return Err(Error::Reassembly(format!(
                "inserted member is requested more than once: {}",
                insertion.name()
            )));
        }
        let position = insertion.position().unwrap_or(logical_count);
        if position > logical_count {
            return Err(Error::Reassembly(format!(
                "inserted member position {position} exceeds the {logical_count} logical members"
            )));
        }
        let name_bytes = insertion.name().as_bytes();
        if !is_exact_portable_raw_name(name_bytes) {
            return Err(Error::Reassembly(format!(
                "inserted member name is not an exact portable ZIP path: {:?}",
                insertion.name()
            )));
        }
        let name_len = u64::try_from(name_bytes.len()).map_err(|_error| {
            Error::InvalidBundle("inserted member name length does not fit u64".to_owned())
        })?;
        if name_len > limits.zip_limits().max_member_name_bytes {
            return Err(Error::Limit {
                kind: crate::LimitKind::MemberNameBytes,
                observed: name_len,
                maximum: limits.zip_limits().max_member_name_bytes,
            });
        }
        if name_bytes.len() > usize::from(u16::MAX) {
            return Err(Error::Reassembly(
                "inserted member name requires ZIP64 filename fields".to_owned(),
            ));
        }
        if catalog
            .entries
            .iter()
            .any(|entry| entry.name() == insertion.name())
        {
            return Err(Error::Reassembly(format!(
                "inserted member duplicates an existing ZIP member: {}",
                insertion.name()
            )));
        }
        let data_len = u64::try_from(insertion.data().len()).map_err(|_error| {
            Error::InvalidBundle("inserted member length does not fit u64".to_owned())
        })?;
        if data_len > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: data_len,
                maximum: limits.max_entry_bytes(),
            });
        }
        if data_len > limits.zip_limits().max_compressed_size {
            return Err(Error::Limit {
                kind: crate::LimitKind::CompressedEntryBytes,
                observed: data_len,
                maximum: limits.zip_limits().max_compressed_size,
            });
        }
        if insertion.data().len() > usize::try_from(u32::MAX).unwrap_or(usize::MAX) {
            return Err(Error::Reassembly(
                "inserted member requires ZIP64 size fields".to_owned(),
            ));
        }
    }
    Ok(())
}

fn add_preparation_map(
    requirements: &mut ReassemblyPreparationRequirements,
    capacity: usize,
    element_size: usize,
) -> Result<()> {
    if capacity == 0 {
        return Ok(());
    }
    let map_slot_overhead = size_of::<usize>().saturating_mul(2).max(16);
    let bytes = capacity
        .checked_mul(element_size.checked_add(map_slot_overhead).ok_or_else(|| {
            Error::Reassembly("reassembly map storage overflows usize".to_owned())
        })?)
        .and_then(|value| value.checked_mul(2))
        .ok_or_else(|| Error::Reassembly("reassembly map storage overflows usize".to_owned()))?;
    requirements.retained_bytes =
        requirements
            .retained_bytes
            .checked_add(bytes)
            .ok_or_else(|| {
                Error::Reassembly("reassembly retained storage overflows usize".to_owned())
            })?;
    requirements.allocations = requirements.allocations.checked_add(1).ok_or_else(|| {
        Error::Reassembly("reassembly allocation count overflows usize".to_owned())
    })?;
    Ok(())
}

fn add_preparation_vec(
    requirements: &mut ReassemblyPreparationRequirements,
    capacity: usize,
    element_size: usize,
) -> Result<()> {
    if capacity == 0 {
        return Ok(());
    }
    let bytes = capacity
        .checked_mul(element_size)
        .ok_or_else(|| Error::Reassembly("reassembly vector storage overflows usize".to_owned()))?;
    requirements.retained_bytes =
        requirements
            .retained_bytes
            .checked_add(bytes)
            .ok_or_else(|| {
                Error::Reassembly("reassembly retained storage overflows usize".to_owned())
            })?;
    requirements.allocations = requirements.allocations.checked_add(1).ok_or_else(|| {
        Error::Reassembly("reassembly allocation count overflows usize".to_owned())
    })?;
    Ok(())
}

fn add_request_traversal(
    requirements: &mut ReassemblyPreparationRequirements,
    insertions: &[EntryInsertion<'_>],
    edits: &[EntryEdit<'_>],
    deleted_names: &[&str],
) -> Result<()> {
    for edit in edits {
        let bytes = edit
            .name()
            .len()
            .checked_add(edit.data().len())
            .ok_or_else(|| {
                Error::Reassembly("reassembly request traversal overflows usize".to_owned())
            })?;
        requirements.traversal_bytes = requirements
            .traversal_bytes
            .checked_add(bytes)
            .ok_or_else(|| Error::Reassembly("reassembly traversal overflows usize".to_owned()))?;
    }
    for name in deleted_names {
        requirements.traversal_bytes = requirements
            .traversal_bytes
            .checked_add(name.len())
            .ok_or_else(|| Error::Reassembly("reassembly traversal overflows usize".to_owned()))?;
    }
    for insertion in insertions {
        let bytes = insertion
            .name()
            .len()
            .checked_add(insertion.data().len())
            .ok_or_else(|| {
                Error::Reassembly("reassembly request traversal overflows usize".to_owned())
            })?;
        requirements.traversal_bytes = requirements
            .traversal_bytes
            .checked_add(bytes)
            .ok_or_else(|| Error::Reassembly("reassembly traversal overflows usize".to_owned()))?;
    }
    Ok(())
}

impl crate::SourceCatalog {
    /// Reassemble this source snapshot after replacing existing members.
    pub fn reassemble_to_bytes(&self, edits: &[EntryEdit<'_>], limits: Limits) -> Result<Vec<u8>> {
        self.package().reassemble_to_bytes(edits, limits)
    }

    /// Reassemble this source snapshot after appending or injecting new
    /// members.
    pub fn reassemble_with_insertions_to_bytes(
        &self,
        insertions: &[EntryInsertion<'_>],
        limits: Limits,
    ) -> Result<Vec<u8>> {
        self.package()
            .reassemble_with_insertions_to_bytes(insertions, limits)
    }

    /// Reassemble this source snapshot after applying insertions,
    /// replacements, and deletions in one transaction.
    pub fn reassemble_with_changes_to_bytes(
        &self,
        insertions: &[EntryInsertion<'_>],
        edits: &[EntryEdit<'_>],
        deleted_names: &[&str],
        limits: Limits,
    ) -> Result<Vec<u8>> {
        self.package()
            .reassemble_with_changes_to_bytes(insertions, edits, deleted_names, limits)
    }

    /// Reassemble this source snapshot after replacing and deleting members.
    pub fn reassemble_with_deletions_to_bytes(
        &self,
        edits: &[EntryEdit<'_>],
        deleted_names: &[&str],
        limits: Limits,
    ) -> Result<Vec<u8>> {
        self.package()
            .reassemble_with_deletions_to_bytes(edits, deleted_names, limits)
    }

    /// Prepare a replacement-only transaction against this source snapshot.
    ///
    /// The plan borrows the snapshot and edited payloads; use
    /// [`PreparedReassembly::execution_requirements`] to precharge the final
    /// ZIP allocation before calling [`PreparedReassembly::execute`].
    pub fn prepare_reassembly<'source>(
        &'source self,
        edits: &'source [EntryEdit<'source>],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.package().prepare_reassembly(edits, limits)
    }

    /// Prepare an insertion-only transaction against this source snapshot.
    pub fn prepare_reassembly_with_insertions<'source>(
        &'source self,
        insertions: &'source [EntryInsertion<'source>],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.package()
            .prepare_reassembly_with_insertions(insertions, limits)
    }

    /// Prepare a replacement/deletion transaction against this source
    /// snapshot.
    pub fn prepare_reassembly_with_deletions<'source>(
        &'source self,
        edits: &'source [EntryEdit<'source>],
        deleted_names: &'source [&'source str],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.package()
            .prepare_reassembly_with_deletions(edits, deleted_names, limits)
    }

    /// Prepare an insertion/replacement/deletion transaction against this
    /// source snapshot.
    pub fn prepare_reassembly_with_changes<'source>(
        &'source self,
        insertions: &'source [EntryInsertion<'source>],
        edits: &'source [EntryEdit<'source>],
        deleted_names: &'source [&'source str],
        limits: Limits,
    ) -> Result<PreparedReassembly<'source>> {
        self.package()
            .prepare_reassembly_with_changes(insertions, edits, deleted_names, limits)
    }
}

impl IntoIterator for Catalog {
    type Item = Entry;
    type IntoIter = std::vec::IntoIter<Entry>;

    fn into_iter(self) -> Self::IntoIter {
        self.entries.into_iter()
    }
}

fn read_source(source: &dyn ReadAt, limits: Limits) -> Result<Arc<[u8]>> {
    let expected = source.version()?;
    let source_length = source.len()?;
    limits.check_input_size(source_length, "ReadAt input")?;
    let length = usize::try_from(source_length).map_err(|_error| {
        Error::InvalidBundle("ReadAt input length does not fit usize".to_owned())
    })?;

    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length)
        .map_err(|_error| Error::Allocation {
            resource: "ReadAt source bytes",
            amount: length,
        })?;
    bytes.resize(length, 0);

    let read_error = source.read_exact_at(0, &mut bytes).err();
    let observed = source.version()?;
    if observed != expected {
        return Err(Error::SourceChanged { expected, observed });
    }
    if let Some(error) = read_error {
        return Err(error.into());
    }

    Ok(bytes.into())
}

fn header_metadata(header: &PhysicalHeader) -> HeaderMetadata {
    HeaderMetadata {
        version_needed: header.version_needed,
        flags: header.flags,
        compression_method: header.compression_method,
        last_modified: DosDateTime {
            time: header.last_mod_time,
            date: header.last_mod_date,
        },
        name: header.name.clone(),
        extra: header.extra.clone(),
        comment: header.comment.clone(),
    }
}

/// Write ordered, uncompressed package members to a physical iWork ZIP.
///
/// The input iterator must be cloneable because the complete member budget is
/// checked before the first byte reaches `sink`. This keeps a rejected
/// package transaction from leaving a partially written physical archive.
/// This is a new logical-package writer: it deliberately emits Store entries
/// and has no physical metadata input. Use `Catalog::write_to` for an untouched
/// preserve-mode round trip.
/// ZIP grammar and implementation details remain private to this crate.
///
/// # Errors
///
/// Returns an error when the entry budget is exceeded or the physical ZIP
/// writer rejects the sink or an entry.
pub fn write_to<'a, I, W>(entries: I, sink: W, limits: Limits) -> Result<()>
where
    I: IntoIterator<Item = (&'a str, &'a [u8])> + Clone,
    W: Write,
{
    let checked_limits = limits.validate()?;
    validate_output(entries.clone(), checked_limits)?;

    let mut writer = StreamingArchiveWriter::with_writer(
        sink,
        soapberry_zip::office::StreamingArchiveLimits::default(),
    );
    for (name, data) in entries {
        writer.write_stored(name, data)?;
    }
    writer.finish()?;
    Ok(())
}

/// Encode ordered, uncompressed package members as a physical iWork ZIP.
///
/// This is a new logical-package writer and intentionally does not preserve
/// metadata from an Entry. Use `Catalog::to_bytes` for an untouched preserve-mode
/// round trip.
///
/// # Errors
///
/// Returns an error when the entry budget is exceeded or the physical ZIP
/// writer rejects an entry.
pub fn to_bytes<'a, I>(entries: I, limits: Limits) -> Result<Vec<u8>>
where
    I: IntoIterator<Item = (&'a str, &'a [u8])> + Clone,
{
    let mut bytes = Vec::new();
    write_to(entries, &mut bytes, limits)?;
    Ok(bytes)
}

fn validate_output<'a, I>(entries: I, limits: Limits) -> Result<()>
where
    I: IntoIterator<Item = (&'a str, &'a [u8])>,
{
    let maximum_entries = u64::try_from(limits.max_entries()).map_err(|error| {
        Error::InvalidBundle(format!(
            "package output entry limit does not fit u64: {error}"
        ))
    })?;
    let mut count = 0usize;
    let mut total = 0u64;
    for (_name, data) in entries {
        count = count.checked_add(1).ok_or_else(|| {
            Error::InvalidBundle("package output entry count overflow".to_owned())
        })?;
        if count > limits.max_entries() {
            let observed = u64::try_from(count).map_err(|error| {
                Error::InvalidBundle(format!(
                    "package output entry count does not fit u64: {error}"
                ))
            })?;
            return Err(Error::Limit {
                kind: crate::LimitKind::Entries,
                observed,
                maximum: maximum_entries,
            });
        }
        let size = u64::try_from(data.len()).map_err(|error| {
            Error::InvalidBundle(format!(
                "package output member length does not fit u64: {error}"
            ))
        })?;
        if size > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: size,
                maximum: limits.max_entry_bytes(),
            });
        }
        total = total
            .checked_add(size)
            .ok_or_else(|| Error::InvalidBundle("package output total size overflow".to_owned()))?;
        if total > limits.max_total_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::TotalBytes,
                observed: total,
                maximum: limits.max_total_bytes(),
            });
        }
    }
    Ok(())
}

fn validate_reassembly_shape(archive: &ZipArchive<'_>) -> Result<ReassemblyShape> {
    let source = archive.source();
    let directory_offset = archive.directory_offset();
    let eocd_offset = archive.eocd_offset();
    if directory_offset > eocd_offset || eocd_offset > source.len() {
        return Err(Error::Reassembly(
            "ZIP central directory range is invalid".to_owned(),
        ));
    }
    let central_directory_size = eocd_offset - directory_offset;
    let tail = source
        .get(eocd_offset..)
        .ok_or_else(|| Error::Reassembly("ZIP end of central directory is truncated".to_owned()))?;
    if tail.len() < 22 || raw_u32(tail, 0) != Some(0x0605_4b50) {
        return Err(Error::Reassembly(
            "ZIP end of central directory is malformed".to_owned(),
        ));
    }
    let comment_len = usize::from(raw_u16(tail, 20).ok_or_else(|| {
        Error::Reassembly("ZIP end of central directory comment length is truncated".to_owned())
    })?);
    let tail_end = 22usize.checked_add(comment_len).ok_or_else(|| {
        Error::Reassembly("ZIP end of central directory comment length overflows".to_owned())
    })?;
    if tail.len() < tail_end {
        return Err(Error::Reassembly(
            "ZIP archive comment is truncated".to_owned(),
        ));
    }
    if raw_u16(tail, 4) != Some(0)
        || raw_u16(tail, 6) != Some(0)
        || raw_u16(tail, 8) != raw_u16(tail, 10)
        || raw_u32(tail, 12) != u32::try_from(central_directory_size).ok()
    {
        return Err(Error::Reassembly(
            "ZIP uses a multi-disk or ZIP64 central-directory layout".to_owned(),
        ));
    }

    let physical_count = archive.physical_entries().count();
    if physical_count > usize::from(u16::MAX)
        || raw_u16(tail, 10) != u16::try_from(physical_count).ok()
    {
        return Err(Error::Reassembly(
            "ZIP entry count requires ZIP64 or is inconsistent".to_owned(),
        ));
    }
    let raw_directory_offset = raw_u32(tail, 16)
        .ok_or_else(|| Error::Reassembly("ZIP central-directory offset is truncated".to_owned()))?;
    let actual_directory_offset = u64::try_from(directory_offset)
        .map_err(|_error| Error::Reassembly("ZIP central offset does not fit u64".to_owned()))?;
    if raw_directory_offset == u32::MAX
        || archive.base_offset() > actual_directory_offset
        || actual_directory_offset - archive.base_offset() != u64::from(raw_directory_offset)
    {
        return Err(Error::Reassembly(
            "ZIP central-directory offset has an unsupported base".to_owned(),
        ));
    }
    if eocd_offset >= 20 && raw_u32(&source[eocd_offset - 20..eocd_offset], 0) == Some(0x0706_4b50)
    {
        return Err(Error::Reassembly(
            "ZIP64 end-of-central-directory locator is not supported by this slice".to_owned(),
        ));
    }
    if eocd_offset >= 76
        && raw_u32(&source[eocd_offset - 76..eocd_offset - 20], 0) == Some(0x0606_4b50)
    {
        return Err(Error::Reassembly(
            "ZIP64 end-of-central-directory record is not supported by this slice".to_owned(),
        ));
    }

    for physical in archive.physical_entries() {
        let local_range = physical.local_record();
        let central_range = physical.central_record();
        let local = source
            .get(local_range.clone())
            .ok_or_else(|| Error::Reassembly("ZIP local record range is truncated".to_owned()))?;
        let central = source
            .get(central_range.clone())
            .ok_or_else(|| Error::Reassembly("ZIP central record range is truncated".to_owned()))?;
        if local.len() < 30
            || central.len() < 46
            || local_range.end > directory_offset
            || central_range.start < directory_offset
            || central_range.end > eocd_offset
        {
            return Err(Error::Reassembly(
                "ZIP member record crosses a structural boundary".to_owned(),
            ));
        }
        if raw_u32(local, 0) != Some(0x0403_4b50)
            || raw_u32(central, 0) != Some(0x0201_4b50)
            || [18usize, 22]
                .into_iter()
                .any(|offset| raw_u32(local, offset) == Some(u32::MAX))
            || [20usize, 24, 42]
                .into_iter()
                .any(|offset| raw_u32(central, offset) == Some(u32::MAX))
        {
            return Err(Error::Reassembly(
                "ZIP member uses ZIP64 fields or has malformed fixed headers".to_owned(),
            ));
        }

        let central_compressed = raw_u32(central, 20).ok_or_else(|| {
            Error::Reassembly("ZIP central compressed size is truncated".to_owned())
        })?;
        let central_uncompressed = raw_u32(central, 24).ok_or_else(|| {
            Error::Reassembly("ZIP central uncompressed size is truncated".to_owned())
        })?;
        if u64::from(central_compressed) != physical.compressed_size()
            || u64::from(central_uncompressed) != physical.uncompressed_size()
        {
            return Err(Error::Reassembly(
                "ZIP central size fields disagree with the parsed entry".to_owned(),
            ));
        }
        let local_offset = raw_u32(central, 42)
            .ok_or_else(|| Error::Reassembly("ZIP local-header offset is truncated".to_owned()))?;
        let expected_offset = u64::try_from(local_range.start)
            .map_err(|_error| Error::Reassembly("ZIP local offset does not fit u64".to_owned()))?
            .checked_sub(archive.base_offset())
            .ok_or_else(|| Error::Reassembly("ZIP local offset has an invalid base".to_owned()))?;
        if u64::from(local_offset) != expected_offset {
            return Err(Error::Reassembly(
                "ZIP central local-header offset is inconsistent".to_owned(),
            ));
        }
    }

    let mut central_cursor = directory_offset;
    for physical_index in archive.physical_indices_in_central_order() {
        let physical = archive.physical_entry(physical_index).ok_or_else(|| {
            Error::Reassembly("central order references a missing ZIP entry".to_owned())
        })?;
        let record = physical.central_record();
        if record.start != central_cursor {
            return Err(Error::Reassembly(
                "ZIP central directory contains an unsupported non-member record or gap".to_owned(),
            ));
        }
        central_cursor = record.end;
    }
    if central_cursor != eocd_offset {
        return Err(Error::Reassembly(
            "ZIP central directory contains an unsupported trailing record or gap".to_owned(),
        ));
    }

    Ok(ReassemblyShape {
        base_offset: archive.base_offset(),
    })
}

fn identical_edits_are_noop(
    entries: &[Entry],
    edits: &[EntryEdit<'_>],
    limits: Limits,
) -> Result<bool> {
    let mut requested_names = HashSet::new();
    requested_names
        .try_reserve(edits.len())
        .map_err(|_error| Error::Allocation {
            resource: "reassembly edit index",
            amount: edits.len(),
        })?;

    let mut identical = true;
    for &edit in edits {
        if !requested_names.insert(edit.name()) {
            return Err(Error::Reassembly(format!(
                "member is edited more than once: {}",
                edit.name()
            )));
        }

        let entry = entries
            .iter()
            .find(|entry| entry.name() == edit.name())
            .ok_or_else(|| {
                Error::Reassembly(format!(
                    "edited member does not exist in the flat catalog: {}",
                    edit.name()
                ))
            })?;
        if entry.is_opaque() {
            return Err(Error::Reassembly(format!(
                "edited member uses unsupported compression method {}: {}",
                entry.metadata().central().compression_method(),
                entry.name()
            )));
        }

        let data_size = u64::try_from(edit.data().len()).map_err(|_error| {
            Error::InvalidBundle("edited member length does not fit u64".to_owned())
        })?;
        if data_size > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: data_size,
                maximum: limits.max_entry_bytes(),
            });
        }
        identical &= entry.data() == edit.data();
    }
    Ok(identical)
}

fn prepare_mutations<'data>(
    archive: &ZipArchive<'_>,
    edits: &[EntryEdit<'data>],
    deleted_names: &[&str],
    limits: Limits,
) -> Result<(HashMap<usize, PreparedEdit<'data>>, HashSet<usize>)> {
    let mut requested_edits = HashMap::new();
    requested_edits
        .try_reserve(edits.len())
        .map_err(|_error| Error::Allocation {
            resource: "reassembly edit index",
            amount: edits.len(),
        })?;
    for &edit in edits {
        if requested_edits.insert(edit.name(), edit).is_some() {
            return Err(Error::Reassembly(format!(
                "member is edited more than once: {}",
                edit.name()
            )));
        }
    }

    let mut requested_deletions = HashSet::new();
    requested_deletions
        .try_reserve(deleted_names.len())
        .map_err(|_error| Error::Allocation {
            resource: "reassembly deletion index",
            amount: deleted_names.len(),
        })?;
    for &name in deleted_names {
        if !requested_deletions.insert(name) {
            return Err(Error::Reassembly(format!(
                "member is deleted more than once: {name}"
            )));
        }
        if requested_edits.contains_key(name) {
            return Err(Error::Reassembly(format!(
                "member cannot be both edited and deleted: {name}"
            )));
        }
    }

    let mut matched = Vec::new();
    matched
        .try_reserve_exact(edits.len())
        .map_err(|_error| Error::Allocation {
            resource: "matched reassembly edits",
            amount: edits.len(),
        })?;
    let mut deleted = HashSet::new();
    deleted
        .try_reserve(deleted_names.len())
        .map_err(|_error| Error::Allocation {
            resource: "matched reassembly deletions",
            amount: deleted_names.len(),
        })?;
    let mut matched_names = HashSet::new();
    let selected_count = edits
        .len()
        .checked_add(deleted_names.len())
        .ok_or_else(|| Error::Reassembly("mutation selection count overflows usize".to_owned()))?;
    matched_names
        .try_reserve(selected_count)
        .map_err(|_error| Error::Allocation {
            resource: "matched reassembly member names",
            amount: selected_count,
        })?;
    let mut total_uncompressed = 0u64;
    for physical in archive.physical_entries() {
        total_uncompressed = total_uncompressed
            .checked_add(physical.uncompressed_size())
            .ok_or_else(|| Error::Reassembly("ZIP uncompressed size overflows u64".to_owned()))?;
    }

    for (index, physical) in archive.physical_entries().enumerate() {
        if physical.is_directory() {
            continue;
        }
        let name = physical.name();
        let selected_for_edit = requested_edits.get(name).copied();
        let selected_for_deletion = requested_deletions.contains(name);
        if selected_for_edit.is_none() && !selected_for_deletion {
            continue;
        }
        if !matched_names.insert(name) {
            return Err(Error::Reassembly(format!(
                "normalized member name selects more than one physical entry: {name}"
            )));
        }
        if selected_for_deletion {
            total_uncompressed = total_uncompressed
                .checked_sub(physical.uncompressed_size())
                .ok_or_else(|| {
                    Error::Reassembly("ZIP uncompressed size underflows during deletion".to_owned())
                })?;
            deleted.insert(index);
            continue;
        }

        let edit = selected_for_edit.ok_or_else(|| {
            Error::Reassembly(format!("selected member has no edit payload: {name}"))
        })?;
        let data_size = u64::try_from(edit.data().len()).map_err(|_error| {
            Error::InvalidBundle("edited member length does not fit u64".to_owned())
        })?;
        if data_size > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: data_size,
                maximum: limits.max_entry_bytes(),
            });
        }
        if physical.local_header().flags != physical.central_header().flags
            || physical.local_header().compression_method
                != physical.central_header().compression_method
        {
            return Err(Error::Reassembly(format!(
                "edited member has inconsistent local and central metadata: {}",
                physical.name()
            )));
        }
        let method = physical.central_header().compression_method;
        if !matches!(method, 0 | 8) {
            return Err(Error::Reassembly(format!(
                "edited member uses unsupported compression method {method}: {}",
                physical.name()
            )));
        }
        let compressed_range = physical.compressed_data_range();
        let local_range = physical.local_record();
        let suffix = &archive.source()[compressed_range.end..local_range.end];
        let descriptor_start = descriptor_start(physical, suffix)?;
        total_uncompressed = total_uncompressed
            .checked_sub(physical.uncompressed_size())
            .and_then(|value| value.checked_add(data_size))
            .ok_or_else(|| Error::Reassembly("ZIP uncompressed size overflows u64".to_owned()))?;
        matched.push(MatchedEdit {
            index,
            edit,
            descriptor_start,
        });
    }
    for edit in edits {
        if !matched_names.contains(edit.name()) {
            return Err(Error::Reassembly(format!(
                "edited member does not exist in the flat catalog: {}",
                edit.name()
            )));
        }
    }
    for &name in deleted_names {
        if !matched_names.contains(name) {
            return Err(Error::Reassembly(format!(
                "deleted member does not exist in the flat catalog: {name}"
            )));
        }
    }
    if total_uncompressed > limits.max_total_bytes() {
        return Err(Error::Limit {
            kind: crate::LimitKind::TotalBytes,
            observed: total_uncompressed,
            maximum: limits.max_total_bytes(),
        });
    }

    let mut prepared = HashMap::new();
    prepared
        .try_reserve(matched.len())
        .map_err(|_error| Error::Allocation {
            resource: "prepared reassembly edits",
            amount: matched.len(),
        })?;
    for matched_edit in matched {
        let physical = archive.physical_entry(matched_edit.index).ok_or_else(|| {
            Error::Reassembly("matched edit references a missing ZIP entry".to_owned())
        })?;
        let data = matched_edit.edit.data();
        let (compressed_size, crc32) =
            measure_replacement(physical.central_header().compression_method, data, limits)?;
        if compressed_size > u32::MAX as usize {
            return Err(Error::Reassembly(format!(
                "edited member is too large for non-ZIP64 reassembly: {}",
                physical.name()
            )));
        }
        prepared.insert(
            matched_edit.index,
            PreparedEdit {
                data,
                compressed_size,
                crc32,
                uncompressed_size: u64::try_from(data.len()).map_err(|_error| {
                    Error::InvalidBundle("edited member length does not fit u64".to_owned())
                })?,
                descriptor_start: matched_edit.descriptor_start,
            },
        );
    }
    Ok((prepared, deleted))
}

fn prepare_insertions<'data>(
    archive: &ZipArchive<'_>,
    requests: &'data [EntryInsertion<'data>],
    limits: Limits,
) -> Result<(Vec<PreparedInsertion<'data>>, u64)> {
    let physical_count = archive.physical_entries().count();
    let final_physical_count = physical_count
        .checked_add(requests.len())
        .ok_or_else(|| Error::Reassembly("ZIP entry count overflows usize".to_owned()))?;
    if final_physical_count > limits.max_entries() {
        return Err(Error::Limit {
            kind: crate::LimitKind::Entries,
            observed: u64::try_from(final_physical_count).unwrap_or(u64::MAX),
            maximum: u64::try_from(limits.max_entries()).unwrap_or(u64::MAX),
        });
    }

    let logical_count = archive
        .physical_entries()
        .filter(|physical| !physical.is_directory())
        .count();
    let zip_limits = limits.zip_limits();
    let mut names = HashSet::new();
    names
        .try_reserve(requests.len())
        .map_err(|_error| Error::Allocation {
            resource: "ZIP insertion names",
            amount: requests.len(),
        })?;
    let mut prepared = Vec::new();
    prepared
        .try_reserve_exact(requests.len())
        .map_err(|_error| Error::Allocation {
            resource: "prepared ZIP insertions",
            amount: requests.len(),
        })?;
    let mut total_data = 0_u64;

    for &request in requests {
        let name_bytes = request.name().as_bytes();
        let position = request.position().unwrap_or(logical_count);
        if position > logical_count {
            return Err(Error::Reassembly(format!(
                "inserted member position {position} exceeds the {logical_count} logical members"
            )));
        }
        if !is_exact_portable_raw_name(name_bytes) {
            return Err(Error::Reassembly(format!(
                "inserted member name is not an exact portable ZIP path: {:?}",
                request.name()
            )));
        }
        let name_len = u64::try_from(name_bytes.len()).map_err(|_error| {
            Error::InvalidBundle("inserted member name length does not fit u64".to_owned())
        })?;
        if name_len > zip_limits.max_member_name_bytes {
            return Err(Error::Limit {
                kind: crate::LimitKind::MemberNameBytes,
                observed: name_len,
                maximum: zip_limits.max_member_name_bytes,
            });
        }
        if name_bytes.len() > usize::from(u16::MAX) {
            return Err(Error::Reassembly(
                "inserted member name requires ZIP64 filename fields".to_owned(),
            ));
        }
        if !names.insert(request.name()) {
            return Err(Error::Reassembly(format!(
                "inserted member is requested more than once: {}",
                request.name()
            )));
        }
        if archive
            .physical_entries()
            .any(|physical| physical.name() == request.name())
        {
            return Err(Error::Reassembly(format!(
                "inserted member duplicates an existing ZIP member: {}",
                request.name()
            )));
        }

        let data_len = u64::try_from(request.data().len()).map_err(|_error| {
            Error::InvalidBundle("inserted member length does not fit u64".to_owned())
        })?;
        if data_len > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: data_len,
                maximum: limits.max_entry_bytes(),
            });
        }
        if data_len > zip_limits.max_compressed_size {
            return Err(Error::Limit {
                kind: crate::LimitKind::CompressedEntryBytes,
                observed: data_len,
                maximum: zip_limits.max_compressed_size,
            });
        }
        if request.data().len() > usize::try_from(u32::MAX).unwrap_or(usize::MAX) {
            return Err(Error::Reassembly(
                "inserted member requires ZIP64 size fields".to_owned(),
            ));
        }
        total_data = total_data
            .checked_add(data_len)
            .ok_or_else(|| Error::Reassembly("inserted ZIP total size overflows u64".to_owned()))?;
        prepared.push(PreparedInsertion { position, request });
    }

    // A stable sort makes equal-position requests deterministic while keeping
    // the caller's explicit order. This is done before any output buffer is
    // allocated and the compact request records retain borrowed payloads.
    prepared.sort_by_key(|insertion| insertion.position);

    let source_metadata = archive.directory_index_report()?.metadata_bytes;
    let added_metadata = requests.iter().try_fold(0_u64, |sum, request| {
        let name_len = u64::try_from(request.name().len()).map_err(|_error| {
            Error::InvalidBundle("inserted member name length does not fit u64".to_owned())
        })?;
        let doubled_name_len = name_len.checked_mul(2).ok_or_else(|| {
            Error::Reassembly("inserted ZIP metadata length overflows u64".to_owned())
        })?;
        sum.checked_add(doubled_name_len).ok_or_else(|| {
            Error::Reassembly("inserted ZIP metadata length overflows u64".to_owned())
        })
    })?;
    let metadata_total = source_metadata.checked_add(added_metadata).ok_or_else(|| {
        Error::Reassembly("reassembled ZIP metadata length overflows u64".to_owned())
    })?;
    if metadata_total > zip_limits.max_metadata_bytes {
        return Err(Error::Limit {
            kind: crate::LimitKind::MetadataBytes,
            observed: metadata_total,
            maximum: zip_limits.max_metadata_bytes,
        });
    }

    Ok((prepared, total_data))
}

fn insertion_local_size(request: EntryInsertion<'_>) -> Result<usize> {
    30usize
        .checked_add(request.name().len())
        .and_then(|size| size.checked_add(request.data().len()))
        .ok_or_else(|| Error::Reassembly("inserted local record length overflows usize".to_owned()))
}

fn insertion_central_size(request: EntryInsertion<'_>) -> Result<usize> {
    46usize.checked_add(request.name().len()).ok_or_else(|| {
        Error::Reassembly("inserted central record length overflows usize".to_owned())
    })
}

fn append_inserted_locals_at(
    output: &mut Vec<u8>,
    insertions: &[PreparedInsertion<'_>],
    position: usize,
    insertion_cursor: &mut usize,
    offset_base: usize,
    offsets: &mut [Option<u64>],
) -> Result<()> {
    while *insertion_cursor < insertions.len() && insertions[*insertion_cursor].position == position
    {
        let insertion = insertions[*insertion_cursor];
        let request = insertion.request;
        let record_size = insertion_local_size(request)?;
        let end = output.len().checked_add(record_size).ok_or_else(|| {
            Error::Reassembly("inserted local record offset overflows".to_owned())
        })?;
        if end > output.capacity() {
            return Err(Error::Reassembly(
                "prepared ZIP output capacity is smaller than an inserted local record".to_owned(),
            ));
        }
        let offset = u64::try_from(output.len()).map_err(|_error| {
            Error::Reassembly("inserted local record offset does not fit u64".to_owned())
        })?;
        append_inserted_local(output, request)?;
        let offset_index = offset_base.checked_add(*insertion_cursor).ok_or_else(|| {
            Error::Reassembly("inserted local offset index overflows usize".to_owned())
        })?;
        let offset_slot = offsets
            .get_mut(offset_index)
            .ok_or_else(|| Error::Reassembly("inserted local offset slot is missing".to_owned()))?;
        *offset_slot = Some(offset);
        *insertion_cursor = (*insertion_cursor).checked_add(1).ok_or_else(|| {
            Error::Reassembly("inserted local record count overflows usize".to_owned())
        })?;
    }
    Ok(())
}

fn append_inserted_local(output: &mut Vec<u8>, request: EntryInsertion<'_>) -> Result<()> {
    let name = request.name().as_bytes();
    let name_len = u16::try_from(name.len()).map_err(|_error| {
        Error::Reassembly("inserted member name does not fit ZIP header".to_owned())
    })?;
    let data_len = u32::try_from(request.data().len()).map_err(|_error| {
        Error::Reassembly("inserted member data does not fit ZIP header".to_owned())
    })?;
    let crc32 = soapberry_zip::crc32(request.data());
    let record_size = insertion_local_size(request)?;
    let end = output
        .len()
        .checked_add(record_size)
        .ok_or_else(|| Error::Reassembly("inserted local record range overflows".to_owned()))?;
    if end > output.capacity() {
        return Err(Error::Reassembly(
            "prepared ZIP output capacity is smaller than an inserted local record".to_owned(),
        ));
    }
    output.extend_from_slice(&0x0403_4b50u32.to_le_bytes());
    output.extend_from_slice(&20u16.to_le_bytes());
    output.extend_from_slice(&0x0800u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&crc32.to_le_bytes());
    output.extend_from_slice(&data_len.to_le_bytes());
    output.extend_from_slice(&data_len.to_le_bytes());
    output.extend_from_slice(&name_len.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(name);
    output.extend_from_slice(request.data());
    debug_assert_eq!(output.len(), end);
    Ok(())
}

fn append_inserted_central(
    output: &mut Vec<u8>,
    request: EntryInsertion<'_>,
    local_offset: Option<u64>,
    base_offset: u64,
) -> Result<()> {
    let local_offset = local_offset.ok_or_else(|| {
        Error::Reassembly("inserted central record has no local-record offset".to_owned())
    })?;
    let relative_offset = local_offset.checked_sub(base_offset).ok_or_else(|| {
        Error::Reassembly("inserted local offset has an invalid ZIP base".to_owned())
    })?;
    let relative_offset = u32::try_from(relative_offset)
        .map_err(|_error| Error::Reassembly("inserted local offset requires ZIP64".to_owned()))?;
    let name = request.name().as_bytes();
    let name_len = u16::try_from(name.len()).map_err(|_error| {
        Error::Reassembly("inserted member name does not fit ZIP header".to_owned())
    })?;
    let data_len = u32::try_from(request.data().len()).map_err(|_error| {
        Error::Reassembly("inserted member data does not fit ZIP header".to_owned())
    })?;
    let crc32 = soapberry_zip::crc32(request.data());
    let record_size = insertion_central_size(request)?;
    let end = output
        .len()
        .checked_add(record_size)
        .ok_or_else(|| Error::Reassembly("inserted central record range overflows".to_owned()))?;
    if end > output.capacity() {
        return Err(Error::Reassembly(
            "prepared ZIP output capacity is smaller than an inserted central record".to_owned(),
        ));
    }
    output.extend_from_slice(&0x0201_4b50u32.to_le_bytes());
    output.extend_from_slice(&20u16.to_le_bytes());
    output.extend_from_slice(&20u16.to_le_bytes());
    output.extend_from_slice(&0x0800u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&crc32.to_le_bytes());
    output.extend_from_slice(&data_len.to_le_bytes());
    output.extend_from_slice(&data_len.to_le_bytes());
    output.extend_from_slice(&name_len.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output.extend_from_slice(&0u32.to_le_bytes());
    output.extend_from_slice(&relative_offset.to_le_bytes());
    output.extend_from_slice(name);
    debug_assert_eq!(output.len(), end);
    Ok(())
}

fn descriptor_start(physical: &PhysicalEntry, suffix: &[u8]) -> Result<Option<usize>> {
    if physical.central_header().flags & 0x0008 == 0 {
        return Ok(None);
    }
    let signed = raw_u32(suffix, 0) == Some(0x0807_4b50);
    let start = if signed { 4 } else { 0 };
    let Some(crc32) = raw_u32(suffix, start) else {
        return Err(Error::Reassembly(format!(
            "edited member has a truncated data descriptor: {}",
            physical.name()
        )));
    };
    let Some(compressed_size) = raw_u32(suffix, start + 4) else {
        return Err(Error::Reassembly(format!(
            "edited member has a truncated data descriptor size: {}",
            physical.name()
        )));
    };
    let Some(uncompressed_size) = raw_u32(suffix, start + 8) else {
        return Err(Error::Reassembly(format!(
            "edited member has a truncated data descriptor length: {}",
            physical.name()
        )));
    };
    if crc32 != physical.crc32()
        || u64::from(compressed_size) != physical.compressed_size()
        || u64::from(uncompressed_size) != physical.uncompressed_size()
    {
        return Err(Error::Reassembly(format!(
            "edited member data descriptor disagrees with its central record: {}",
            physical.name()
        )));
    }
    Ok(Some(start))
}

fn measure_replacement(method: u16, data: &[u8], limits: Limits) -> Result<(usize, u32)> {
    let crc32 = soapberry_zip::crc32(data);
    match method {
        0 => Ok((data.len(), crc32)),
        8 => {
            let max = usize::try_from(limits.max_input_bytes()).map_err(|_error| {
                Error::InvalidBundle("reassembly output limit does not fit usize".to_owned())
            })?;
            let bounded = CountingBuffer::new(max);
            let mut encoder = DeflateEncoder::new(bounded, Compression::default());
            encoder.write_all(data)?;
            let bounded = encoder.finish()?;
            Ok((bounded.written(), crc32))
        },
        other => Err(Error::Reassembly(format!(
            "compression method {other} cannot be edited"
        ))),
    }
}

fn reassembled_output_size(
    archive: &ZipArchive<'_>,
    prepared: &HashMap<usize, PreparedEdit<'_>>,
    deleted: &HashSet<usize>,
    insertions: &[PreparedInsertion<'_>],
) -> Result<u64> {
    let source = archive.source();
    let prelude_end = archive
        .physical_entries()
        .next()
        .map_or(archive.directory_offset(), |entry| {
            entry.local_record().start
        });
    let mut size = u64::try_from(prelude_end)
        .map_err(|_error| Error::Reassembly("ZIP prelude length does not fit u64".to_owned()))?;
    let mut insertion_cursor = 0usize;
    let mut logical_position = 0usize;
    for (index, physical) in archive.physical_entries().enumerate() {
        if !physical.is_directory() {
            while insertion_cursor < insertions.len()
                && insertions[insertion_cursor].position == logical_position
            {
                let insertion_size = insertion_local_size(insertions[insertion_cursor].request)?;
                size = size
                    .checked_add(u64::try_from(insertion_size).map_err(|_error| {
                        Error::Reassembly(
                            "inserted ZIP local record length does not fit u64".to_owned(),
                        )
                    })?)
                    .ok_or_else(|| {
                        Error::Reassembly("reassembled ZIP length overflows u64".to_owned())
                    })?;
                insertion_cursor = insertion_cursor.checked_add(1).ok_or_else(|| {
                    Error::Reassembly("inserted ZIP position overflows usize".to_owned())
                })?;
            }
        }
        if deleted.contains(&index) {
            if !physical.is_directory() {
                logical_position = logical_position.checked_add(1).ok_or_else(|| {
                    Error::Reassembly("logical ZIP member position overflows usize".to_owned())
                })?;
            }
            continue;
        }
        let local_len = if let Some(edit) = prepared.get(&index) {
            let header_len = physical
                .compressed_data_range()
                .start
                .checked_sub(physical.local_record().start)
                .ok_or_else(|| Error::Reassembly("ZIP local header range is invalid".to_owned()))?;
            let suffix_len = physical
                .local_record()
                .end
                .checked_sub(physical.compressed_data_range().end)
                .ok_or_else(|| Error::Reassembly("ZIP descriptor range is invalid".to_owned()))?;
            header_len
                .checked_add(edit.compressed_size)
                .and_then(|value| value.checked_add(suffix_len))
                .ok_or_else(|| {
                    Error::Reassembly("reassembled local record overflows usize".to_owned())
                })?
        } else {
            source[physical.local_record()].len()
        };
        size = size
            .checked_add(u64::try_from(local_len).map_err(|_error| {
                Error::Reassembly("reassembled local record length does not fit u64".to_owned())
            })?)
            .ok_or_else(|| Error::Reassembly("reassembled ZIP length overflows u64".to_owned()))?;
        if !physical.is_directory() {
            logical_position = logical_position.checked_add(1).ok_or_else(|| {
                Error::Reassembly("logical ZIP member position overflows usize".to_owned())
            })?;
        }
    }
    while insertion_cursor < insertions.len()
        && insertions[insertion_cursor].position == logical_position
    {
        let insertion_size = insertion_local_size(insertions[insertion_cursor].request)?;
        size = size
            .checked_add(u64::try_from(insertion_size).map_err(|_error| {
                Error::Reassembly("inserted ZIP local record length does not fit u64".to_owned())
            })?)
            .ok_or_else(|| Error::Reassembly("reassembled ZIP length overflows u64".to_owned()))?;
        insertion_cursor = insertion_cursor
            .checked_add(1)
            .ok_or_else(|| Error::Reassembly("inserted ZIP position overflows usize".to_owned()))?;
    }
    if insertion_cursor != insertions.len() {
        return Err(Error::Reassembly(
            "inserted ZIP positions do not match the source member sequence".to_owned(),
        ));
    }
    let mut central_size = 0usize;
    for physical_index in archive.physical_indices_in_central_order() {
        if deleted.contains(&physical_index) {
            continue;
        }
        let physical = archive.physical_entry(physical_index).ok_or_else(|| {
            Error::Reassembly("central order references a missing ZIP entry".to_owned())
        })?;
        central_size = central_size
            .checked_add(physical.central_record().len())
            .ok_or_else(|| {
                Error::Reassembly("reassembled central directory length overflows usize".to_owned())
            })?;
    }
    for insertion in insertions {
        central_size = central_size
            .checked_add(insertion_central_size(insertion.request)?)
            .ok_or_else(|| {
                Error::Reassembly("inserted central directory length overflows usize".to_owned())
            })?;
    }
    let tail_size = source
        .len()
        .checked_sub(archive.eocd_offset())
        .ok_or_else(|| Error::Reassembly("ZIP tail range is invalid".to_owned()))?;
    size = size
        .checked_add(u64::try_from(central_size).map_err(|_error| {
            Error::Reassembly("central directory length does not fit u64".to_owned())
        })?)
        .and_then(|value| value.checked_add(u64::try_from(tail_size).ok()?))
        .ok_or_else(|| Error::Reassembly("reassembled ZIP length overflows u64".to_owned()))?;
    Ok(size)
}

fn validate_inserted_output_shape(
    archive: &ZipArchive<'_>,
    prepared: &HashMap<usize, PreparedEdit<'_>>,
    deleted: &HashSet<usize>,
    insertions: &[PreparedInsertion<'_>],
    expected_output_size: u64,
) -> Result<()> {
    let physical_count = archive.physical_entries().count();
    let final_count = physical_count
        .checked_sub(deleted.len())
        .and_then(|count| count.checked_add(insertions.len()))
        .ok_or_else(|| Error::Reassembly("reassembled ZIP entry count overflows".to_owned()))?;
    if final_count > usize::from(u16::MAX) {
        return Err(Error::Reassembly(
            "reassembled ZIP entry count requires ZIP64".to_owned(),
        ));
    }

    let source = archive.source();
    let prelude_end = archive
        .physical_entries()
        .next()
        .map_or(archive.directory_offset(), |entry| {
            entry.local_record().start
        });
    let mut cursor = u64::try_from(prelude_end)
        .map_err(|_error| Error::Reassembly("ZIP prelude length does not fit u64".to_owned()))?;
    let base_offset = archive.base_offset();
    let mut insertion_cursor = 0usize;
    let mut logical_position = 0usize;

    let check_offset = |offset: u64| -> Result<()> {
        let relative = offset.checked_sub(base_offset).ok_or_else(|| {
            Error::Reassembly("reassembled local offset has an invalid base".to_owned())
        })?;
        if relative > u64::from(u32::MAX) {
            return Err(Error::Reassembly(
                "reassembled local offset requires ZIP64".to_owned(),
            ));
        }
        Ok(())
    };
    let add_length = |cursor: &mut u64, length: usize| -> Result<()> {
        *cursor = cursor
            .checked_add(u64::try_from(length).map_err(|_error| {
                Error::Reassembly("reassembled ZIP record length does not fit u64".to_owned())
            })?)
            .ok_or_else(|| Error::Reassembly("reassembled ZIP length overflows u64".to_owned()))?;
        Ok(())
    };

    for (index, physical) in archive.physical_entries().enumerate() {
        if !physical.is_directory() {
            while insertion_cursor < insertions.len()
                && insertions[insertion_cursor].position == logical_position
            {
                check_offset(cursor)?;
                add_length(
                    &mut cursor,
                    insertion_local_size(insertions[insertion_cursor].request)?,
                )?;
                insertion_cursor = insertion_cursor.checked_add(1).ok_or_else(|| {
                    Error::Reassembly("inserted ZIP position overflows usize".to_owned())
                })?;
            }
        }
        if !deleted.contains(&index) {
            check_offset(cursor)?;
            let local_len = if let Some(edit) = prepared.get(&index) {
                let header_len = physical
                    .compressed_data_range()
                    .start
                    .checked_sub(physical.local_record().start)
                    .ok_or_else(|| {
                        Error::Reassembly("ZIP local header range is invalid".to_owned())
                    })?;
                let suffix_len = physical
                    .local_record()
                    .end
                    .checked_sub(physical.compressed_data_range().end)
                    .ok_or_else(|| {
                        Error::Reassembly("ZIP descriptor range is invalid".to_owned())
                    })?;
                header_len
                    .checked_add(edit.compressed_size)
                    .and_then(|value| value.checked_add(suffix_len))
                    .ok_or_else(|| {
                        Error::Reassembly("reassembled local record overflows usize".to_owned())
                    })?
            } else {
                source[physical.local_record()].len()
            };
            add_length(&mut cursor, local_len)?;
        }
        if !physical.is_directory() {
            logical_position = logical_position.checked_add(1).ok_or_else(|| {
                Error::Reassembly("logical ZIP member position overflows usize".to_owned())
            })?;
        }
    }
    while insertion_cursor < insertions.len()
        && insertions[insertion_cursor].position == logical_position
    {
        check_offset(cursor)?;
        add_length(
            &mut cursor,
            insertion_local_size(insertions[insertion_cursor].request)?,
        )?;
        insertion_cursor = insertion_cursor
            .checked_add(1)
            .ok_or_else(|| Error::Reassembly("inserted ZIP position overflows usize".to_owned()))?;
    }
    if insertion_cursor != insertions.len() {
        return Err(Error::Reassembly(
            "inserted ZIP positions do not match the source member sequence".to_owned(),
        ));
    }

    let directory_offset = cursor;
    check_offset(directory_offset)?;
    let mut central_size = 0usize;
    for physical_index in archive.physical_indices_in_central_order() {
        if deleted.contains(&physical_index) {
            continue;
        }
        let physical = archive.physical_entry(physical_index).ok_or_else(|| {
            Error::Reassembly("central order references a missing ZIP entry".to_owned())
        })?;
        central_size = central_size
            .checked_add(physical.central_record().len())
            .ok_or_else(|| {
                Error::Reassembly("central directory length overflows usize".to_owned())
            })?;
    }
    for insertion in insertions {
        central_size = central_size
            .checked_add(insertion_central_size(insertion.request)?)
            .ok_or_else(|| {
                Error::Reassembly("central directory length overflows usize".to_owned())
            })?;
    }
    if central_size > usize::try_from(u32::MAX).unwrap_or(usize::MAX) {
        return Err(Error::Reassembly(
            "reassembled central directory requires ZIP64".to_owned(),
        ));
    }
    let tail_size = source
        .len()
        .checked_sub(archive.eocd_offset())
        .ok_or_else(|| Error::Reassembly("ZIP tail range is invalid".to_owned()))?;
    let final_size = directory_offset
        .checked_add(u64::try_from(central_size).map_err(|_error| {
            Error::Reassembly("central directory length does not fit u64".to_owned())
        })?)
        .and_then(|value| value.checked_add(u64::try_from(tail_size).ok()?))
        .ok_or_else(|| Error::Reassembly("reassembled ZIP length overflows u64".to_owned()))?;
    if final_size != expected_output_size {
        return Err(Error::Reassembly(format!(
            "reassembled ZIP numeric preflight disagrees with measured size (expected {expected_output_size}, observed {final_size})"
        )));
    }
    Ok(())
}

fn verify_inserted_reassembly(
    output: &[u8],
    source_archive: &ZipArchive<'_>,
    prepared: &HashMap<usize, PreparedEdit<'_>>,
    deleted: &HashSet<usize>,
    insertions: &[PreparedInsertion<'_>],
    limits: Limits,
) -> Result<()> {
    let candidate = ZipArchive::new_with_limits(output, limits)?;
    validate_reassembly_shape(&candidate)?;
    let expected_count = source_archive
        .physical_entries()
        .count()
        .checked_sub(deleted.len())
        .and_then(|count| count.checked_add(insertions.len()))
        .ok_or_else(|| Error::Reassembly("candidate ZIP entry count overflows".to_owned()))?;
    if candidate.physical_entries().count() != expected_count {
        return Err(Error::Reassembly(
            "candidate ZIP entry count disagrees with the prepared transaction".to_owned(),
        ));
    }

    for insertion in insertions {
        let request = insertion.request;
        let mut matches = candidate
            .physical_entries()
            .filter(|physical| physical.raw_name() == request.name().as_bytes());
        let entry = matches.next().ok_or_else(|| {
            Error::Reassembly(format!(
                "candidate ZIP is missing inserted member: {}",
                request.name()
            ))
        })?;
        if matches.next().is_some()
            || entry.local_header().name.as_ref() != request.name().as_bytes()
            || entry.central_header().compression_method != 0
            || entry.local_header().compression_method != 0
        {
            return Err(Error::Reassembly(format!(
                "candidate ZIP inserted member is ambiguous or noncanonical: {}",
                request.name()
            )));
        }
        if candidate.read_entry(entry)? != request.data() {
            return Err(Error::Reassembly(format!(
                "candidate ZIP inserted payload disagrees with the request: {}",
                request.name()
            )));
        }
    }

    for (&index, edit) in prepared {
        if deleted.contains(&index) {
            return Err(Error::Reassembly(
                "candidate verification found an edited/deleted overlap".to_owned(),
            ));
        }
        let source = source_archive.physical_entry(index).ok_or_else(|| {
            Error::Reassembly("candidate verification references a missing source entry".to_owned())
        })?;
        let candidate_entry = candidate
            .physical_entries()
            .find(|physical| physical.name() == source.name())
            .ok_or_else(|| {
                Error::Reassembly(format!(
                    "candidate ZIP is missing edited member: {}",
                    source.name()
                ))
            })?;
        if candidate.read_entry(candidate_entry)? != edit.data {
            return Err(Error::Reassembly(format!(
                "candidate ZIP edited payload disagrees with the request: {}",
                source.name()
            )));
        }
    }

    // Existing local records are the preservation authority. Compare every
    // retained unedited record after the candidate parser has recalculated its
    // ranges; insertion shifts offsets but must not rewrite these bytes.
    for (index, source) in source_archive.physical_entries().enumerate() {
        if deleted.contains(&index) || prepared.contains_key(&index) {
            continue;
        }
        let candidate_entry = candidate
            .physical_entries()
            .find(|physical| physical.raw_name() == source.raw_name())
            .ok_or_else(|| {
                Error::Reassembly(format!(
                    "candidate ZIP is missing retained member: {}",
                    source.name()
                ))
            })?;
        let candidate_local = candidate
            .source()
            .get(candidate_entry.local_record())
            .ok_or_else(|| {
                Error::Reassembly("candidate local record range is truncated".to_owned())
            })?;
        let source_local = source_archive
            .source()
            .get(source.local_record())
            .ok_or_else(|| {
                Error::Reassembly("source local record range is truncated".to_owned())
            })?;
        if candidate_local.len() != source_local.len() || candidate_local != source_local {
            return Err(Error::Reassembly(format!(
                "candidate ZIP rewrote retained local record: {}",
                source.name()
            )));
        }
    }
    Ok(())
}

fn append_edited_local(
    output: &mut Vec<u8>,
    source: &[u8],
    physical: &PhysicalEntry,
    edit: &PreparedEdit<'_>,
) -> Result<()> {
    let local = physical.local_record();
    let compressed = physical.compressed_data_range();
    let header_len = compressed
        .start
        .checked_sub(local.start)
        .ok_or_else(|| Error::Reassembly("ZIP local header range is invalid".to_owned()))?;
    let header_start = output.len();
    output.extend_from_slice(&source[local.start..compressed.start]);
    if edit.descriptor_start.is_none() {
        patch_u32_at(output, header_start + 14, edit.crc32, "local CRC-32")?;
        patch_u32_at(
            output,
            header_start + 18,
            u32::try_from(edit.compressed_size).map_err(|_error| {
                Error::Reassembly("edited compressed size does not fit u32".to_owned())
            })?,
            "local compressed size",
        )?;
        patch_u32_at(
            output,
            header_start + 22,
            u32::try_from(edit.uncompressed_size).map_err(|_error| {
                Error::Reassembly("edited uncompressed size does not fit u32".to_owned())
            })?,
            "local uncompressed size",
        )?;
    }
    let compressed_start = output.len();
    match physical.central_header().compression_method {
        0 => output.extend_from_slice(edit.data),
        8 => {
            let bounded = OutputBuffer::new(output, edit.compressed_size);
            let mut encoder = DeflateEncoder::new(bounded, Compression::default());
            encoder.write_all(edit.data)?;
            let bounded = encoder.finish()?;
            if bounded.written() != edit.compressed_size {
                return Err(Error::Reassembly(
                    "edited member compression size changed between preflight and execution"
                        .to_owned(),
                ));
            }
        },
        method => {
            return Err(Error::Reassembly(format!(
                "compression method {method} cannot be edited"
            )));
        },
    }
    if output.len() - compressed_start != edit.compressed_size {
        return Err(Error::Reassembly(
            "edited member output size changed during execution".to_owned(),
        ));
    }
    let suffix_start = output.len();
    output.extend_from_slice(&source[compressed.end..local.end]);
    if let Some(descriptor_start) = edit.descriptor_start {
        let descriptor = suffix_start.checked_add(descriptor_start).ok_or_else(|| {
            Error::Reassembly("data descriptor offset overflows usize".to_owned())
        })?;
        patch_u32_at(output, descriptor, edit.crc32, "descriptor CRC-32")?;
        patch_u32_at(
            output,
            descriptor + 4,
            u32::try_from(edit.compressed_size).map_err(|_error| {
                Error::Reassembly("edited descriptor compressed size does not fit u32".to_owned())
            })?,
            "descriptor compressed size",
        )?;
        patch_u32_at(
            output,
            descriptor + 8,
            u32::try_from(edit.uncompressed_size).map_err(|_error| {
                Error::Reassembly("edited descriptor uncompressed size does not fit u32".to_owned())
            })?,
            "descriptor uncompressed size",
        )?;
    }
    debug_assert_eq!(
        header_len + edit.compressed_size + (local.end - compressed.end),
        output.len() - header_start
    );
    Ok(())
}

fn patch_central_record(
    record: &mut [u8],
    local_offset: u64,
    prepared_edit: Option<&PreparedEdit<'_>>,
    base_offset: u64,
) -> Result<()> {
    let relative_offset = local_offset.checked_sub(base_offset).ok_or_else(|| {
        Error::Reassembly("reassembled local offset has an invalid base".to_owned())
    })?;
    patch_u32_at(
        record,
        42,
        u32::try_from(relative_offset).map_err(|_error| {
            Error::Reassembly("reassembled local offset does not fit u32".to_owned())
        })?,
        "central local-header offset",
    )?;
    if let Some(edit) = prepared_edit {
        patch_u32_at(record, 16, edit.crc32, "central CRC-32")?;
        patch_u32_at(
            record,
            20,
            u32::try_from(edit.compressed_size).map_err(|_error| {
                Error::Reassembly("central compressed size does not fit u32".to_owned())
            })?,
            "central compressed size",
        )?;
        patch_u32_at(
            record,
            24,
            u32::try_from(edit.uncompressed_size).map_err(|_error| {
                Error::Reassembly("central uncompressed size does not fit u32".to_owned())
            })?,
            "central uncompressed size",
        )?;
    }
    Ok(())
}

fn patch_end_of_central_directory(
    tail: &mut [u8],
    directory_offset: u64,
    base_offset: u64,
    central_directory_size: usize,
    entry_count: usize,
) -> Result<()> {
    let relative_offset = directory_offset.checked_sub(base_offset).ok_or_else(|| {
        Error::Reassembly("reassembled central offset has an invalid base".to_owned())
    })?;
    let count = u16::try_from(entry_count).map_err(|_error| {
        Error::Reassembly("reassembled ZIP entry count requires ZIP64".to_owned())
    })?;
    patch_u16_at(tail, 8, count, "end-of-central-directory disk entry count")?;
    patch_u16_at(tail, 10, count, "end-of-central-directory entry count")?;
    patch_u32_at(
        tail,
        12,
        u32::try_from(central_directory_size).map_err(|_error| {
            Error::Reassembly("reassembled central directory size requires ZIP64".to_owned())
        })?,
        "end-of-central-directory central size",
    )?;
    patch_u32_at(
        tail,
        16,
        u32::try_from(relative_offset).map_err(|_error| {
            Error::Reassembly("reassembled central directory offset does not fit u32".to_owned())
        })?,
        "end-of-central-directory offset",
    )?;
    Ok(())
}

fn patch_u16_at(bytes: &mut [u8], start: usize, value: u16, label: &str) -> Result<()> {
    let end = start
        .checked_add(2)
        .ok_or_else(|| Error::Reassembly(format!("{label} offset overflows usize")))?;
    let target = bytes
        .get_mut(start..end)
        .ok_or_else(|| Error::Reassembly(format!("{label} is truncated")))?;
    target.copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn patch_u32_at(bytes: &mut [u8], start: usize, value: u32, label: &str) -> Result<()> {
    let end = start
        .checked_add(4)
        .ok_or_else(|| Error::Reassembly(format!("{label} offset overflows usize")))?;
    let target = bytes
        .get_mut(start..end)
        .ok_or_else(|| Error::Reassembly(format!("{label} is truncated")))?;
    target.copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn raw_u16(bytes: &[u8], start: usize) -> Option<u16> {
    bytes
        .get(start..start.checked_add(2)?)
        .map(|value| u16::from_le_bytes([value[0], value[1]]))
}

fn raw_u32(bytes: &[u8], start: usize) -> Option<u32> {
    bytes
        .get(start..start.checked_add(4)?)
        .map(|value| u32::from_le_bytes([value[0], value[1], value[2], value[3]]))
}

fn diagnostic_fingerprint(bytes: &[u8]) -> u64 {
    bytes.iter().fold(0xcbf2_9ce4_8422_2325_u64, |value, byte| {
        (value ^ u64::from(*byte)).wrapping_mul(0x0000_0100_0000_01b3)
    })
}

fn preflight_flat_logical_entries(
    archive: &ZipArchive<'_>,
    limits: LogicalEntryLimits,
) -> Result<()> {
    let mut seen_metadata = HashSet::new();
    for physical in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        if limits.includes_metadata() {
            preflight_semantic_metadata_authority(physical, b"", limits, &mut seen_metadata)?;
        }
        preflight_logical_entry(physical, physical.raw_name(), limits)?;
    }
    Ok(())
}

pub(crate) fn semantic_nested_index_name(archive: &ZipArchive<'_>) -> Result<Option<String>> {
    Ok(semantic_nested_index_entry(archive)?.map(|entry| entry.name().to_owned()))
}

pub(crate) fn semantic_nested_index_entry<'archive, 'data>(
    archive: &'archive ZipArchive<'data>,
) -> Result<Option<&'archive PhysicalEntry>> {
    let mut selected: Option<&PhysicalEntry> = None;
    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        let central_exact = is_exact_semantic_nested_index(entry.raw_name());
        let local_exact = is_exact_semantic_nested_index(&entry.local_header().name);
        let central_alias = !central_exact
            && (entry.name().rsplit('/').next() == Some("Index.zip")
                || raw_has_index_basename(entry.raw_name()));
        let local_collision =
            !central_exact && (local_exact || raw_has_index_basename(&entry.local_header().name));
        if central_alias || local_collision {
            return Err(Error::InvalidBundle(format!(
                "semantic package contains a non-canonical raw Index.zip authority: {:?}",
                String::from_utf8_lossy(entry.raw_name())
            )));
        }
        if !central_exact {
            continue;
        }
        if let Some(first) = selected {
            return Err(Error::InvalidBundle(format!(
                "iWork package contains ambiguous exact nested indexes: {} and {}",
                first.name(),
                entry.name()
            )));
        }
        selected = Some(entry);
    }
    Ok(selected)
}

fn raw_has_index_basename(raw_name: &[u8]) -> bool {
    raw_name
        .split(|byte| matches!(*byte, b'/' | b'\\'))
        .next_back()
        == Some(b"Index.zip".as_slice())
}

fn is_exact_semantic_nested_index(raw_name: &[u8]) -> bool {
    is_exact_portable_raw_name(raw_name)
        && (raw_name == b"Index.zip" || raw_name.ends_with(b"/Index.zip"))
}

pub(crate) fn semantic_detection_root_entry<'archive, 'data>(
    archive: &'archive ZipArchive<'data>,
    nested: bool,
) -> Result<Option<&'archive PhysicalEntry>> {
    let authority = if nested {
        b"Document.iwa".as_slice()
    } else {
        b"Index/Document.iwa".as_slice()
    };
    let normalized_authority = if nested {
        "Document.iwa"
    } else {
        "Index/Document.iwa"
    };
    let mut selected: Option<&PhysicalEntry> = None;
    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        let central_exact = entry.raw_name() == authority;
        let local_exact = entry.local_header().name.as_ref() == authority;
        let central_alias = entry.raw_name() != authority
            && (entry.name() == normalized_authority
                || raw_path_normalizes_to(entry.raw_name(), authority));
        let local_collision = !central_exact
            && (local_exact || raw_path_normalizes_to(&entry.local_header().name, authority));
        if central_alias || local_collision {
            return Err(Error::InvalidBundle(format!(
                "semantic package contains a non-canonical raw Document.iwa authority: {:?}",
                String::from_utf8_lossy(entry.raw_name())
            )));
        }
        if !central_exact {
            continue;
        }
        if selected.is_some() {
            return Err(Error::InvalidBundle(
                "iWork package contains multiple exact Document.iwa components".to_owned(),
            ));
        }
        selected = Some(entry);
    }
    Ok(selected)
}

pub(crate) fn raw_path_normalizes_to(raw_name: &[u8], authority: &[u8]) -> bool {
    let mut expected = authority.split(|byte| *byte == b'/');
    let first = expected.next();
    let second = expected.next();
    let expected_depth = usize::from(first.is_some()) + usize::from(second.is_some());
    if expected.next().is_some() {
        return false;
    }

    let mut retained = [None, None];
    let mut depth = 0_usize;
    for component in raw_name.split(|byte| matches!(*byte, b'/' | b'\\')) {
        if component.is_empty() || component == b"." {
            continue;
        }
        if component == b".." {
            if depth != 0 {
                depth -= 1;
                if depth < retained.len() {
                    retained[depth] = None;
                }
            }
            continue;
        }
        if depth < retained.len() {
            retained[depth] = Some(component);
        }
        depth = depth.saturating_add(1);
    }
    depth == expected_depth && retained[0] == first && retained[1] == second
}

pub(crate) fn reject_semantic_aliases(archive: &ZipArchive<'_>) -> Result<()> {
    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        let normalized_iwa = crate::zip::is_iwa_name(entry.name())
            && (entry.name().starts_with("Index/") || !entry.name().contains('/'));
        let normalized_index = entry.name().rsplit('/').next() == Some("Index.zip");
        if (normalized_iwa && semantic_iwa_name(entry).is_none())
            || (normalized_index
                && !(is_exact_portable_raw_name(entry.raw_name())
                    && (entry.raw_name() == b"Index.zip"
                        || entry.raw_name().ends_with(b"/Index.zip"))))
        {
            return Err(Error::InvalidBundle(format!(
                "semantic package contains a non-canonical raw authority: {:?}",
                String::from_utf8_lossy(entry.raw_name())
            )));
        }
    }
    Ok(())
}

pub(crate) fn semantic_iwa_name(physical: &PhysicalEntry) -> Option<&str> {
    semantic_iwa_name_in(physical, false)
}

pub(crate) fn semantic_nested_iwa_name(physical: &PhysicalEntry) -> Option<&str> {
    semantic_iwa_name_in(physical, true)
}

fn semantic_iwa_name_in(physical: &PhysicalEntry, allow_root: bool) -> Option<&str> {
    let raw_name = physical.raw_name();
    if !is_exact_portable_raw_name(raw_name)
        || !(raw_name.starts_with(b"Index/") || allow_root && !raw_name.contains(&b'/'))
        || !raw_name.ends_with(b".iwa")
    {
        return None;
    }
    std::str::from_utf8(raw_name).ok()
}

fn is_exact_portable_raw_name(raw_name: &[u8]) -> bool {
    let Ok(name) = std::str::from_utf8(raw_name) else {
        return false;
    };
    !name.is_empty()
        && !name.starts_with('/')
        && !name.ends_with('/')
        && !name.contains(['\0', '\\'])
        && !name.chars().any(char::is_control)
        && !name.split('/').any(|component| {
            component.is_empty() || matches!(component, "." | "..") || component.contains(':')
        })
}

pub(crate) fn preflight_semantic_iwa(physical: &PhysicalEntry, name: &str) -> Result<()> {
    preflight_semantic_supported_entry(physical, "canonical IWA entry", name)
}

pub(crate) fn preflight_semantic_container(physical: &PhysicalEntry, name: &str) -> Result<()> {
    preflight_semantic_supported_entry(physical, "canonical container", name)
}

pub(crate) fn preflight_semantic_iwa_entries(archive: &ZipArchive<'_>, nested: bool) -> Result<()> {
    let mut seen = HashSet::new();
    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        let name = if nested {
            semantic_nested_iwa_name(entry)
        } else {
            semantic_iwa_name(entry)
        };
        let Some(name) = name else {
            if nested && !is_semantic_irrelevant_payload(entry.raw_name()) {
                return Err(Error::InvalidBundle(format!(
                    "legacy package index contains a non-canonical IWA member: {}",
                    entry.name()
                )));
            }
            continue;
        };
        preflight_semantic_iwa(entry, name)?;
        seen.try_reserve(1).map_err(|_error| Error::Allocation {
            resource: "semantic IWA authority names",
            amount: 1,
        })?;
        if !seen.insert(name) {
            return Err(Error::InvalidBundle(format!(
                "duplicate semantic IWA authority is ambiguous: {name}"
            )));
        }
    }
    Ok(())
}

fn preflight_semantic_supported_entry(
    physical: &PhysicalEntry,
    label: &str,
    name: &str,
) -> Result<()> {
    let local = physical.local_header();
    let central = physical.central_header();
    if local.name.as_ref() != central.name.as_ref() {
        return Err(Error::InvalidBundle(format!(
            "{label} {name} has mismatched local and central names"
        )));
    }
    if local.compression_method != central.compression_method {
        return Err(Error::InvalidBundle(format!(
            "{label} {name} has mismatched local and central compression methods"
        )));
    }
    if local.flags != central.flags {
        return Err(Error::InvalidBundle(format!(
            "{label} {name} has mismatched local and central flags"
        )));
    }
    if !matches!(central.compression_method, 0 | 8) {
        return Err(Error::InvalidBundle(format!(
            "{label} {name} uses unsupported ZIP compression"
        )));
    }
    Ok(())
}

fn preflight_legacy_outer_logical_entries(
    archive: &ZipArchive<'_>,
    index_name: &str,
    limits: LogicalEntryLimits,
) -> Result<()> {
    let raw_prefix = legacy_raw_outer_prefix(archive, index_name)?;
    let mut seen_metadata = HashSet::new();
    for physical in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory() && entry.name() != index_name)
    {
        if limits.includes_metadata() {
            preflight_semantic_metadata_authority(
                physical,
                raw_prefix,
                limits,
                &mut seen_metadata,
            )?;
        }
        let raw_name = physical.raw_name();
        if let Some(logical_name) = raw_name.strip_prefix(raw_prefix) {
            preflight_logical_entry(physical, logical_name, limits)?;
        }
    }
    Ok(())
}

fn preflight_semantic_metadata_authority(
    physical: &PhysicalEntry,
    raw_prefix: &[u8],
    limits: LogicalEntryLimits,
    seen: &mut HashSet<&'static [u8]>,
) -> Result<()> {
    let central = physical.raw_name().strip_prefix(raw_prefix);
    let local = physical.local_header().name.strip_prefix(raw_prefix);
    let Some(authority) = semantic_metadata_authority_collision(central, local, limits)? else {
        return Ok(());
    };
    if !seen.insert(authority) {
        return Err(Error::InvalidBundle(format!(
            "duplicate semantic metadata authority is ambiguous: {}",
            String::from_utf8_lossy(authority)
        )));
    }
    Ok(())
}

fn semantic_metadata_authority_collision(
    central: Option<&[u8]>,
    local: Option<&[u8]>,
    limits: LogicalEntryLimits,
) -> Result<Option<&'static [u8]>> {
    for &authority in [
        b"Metadata/Properties.plist".as_slice(),
        b"Metadata/BuildVersionHistory.plist",
        b"Metadata/DocumentIdentifier",
    ]
    .as_slice()
    {
        if !limits.selects_metadata_authority(authority) {
            continue;
        }
        let central_exact = central == Some(authority);
        let local_exact = local == Some(authority);
        let central_alias = central
            .is_some_and(|name| name != authority && raw_path_normalizes_to(name, authority));
        let local_alias =
            local.is_some_and(|name| name != authority && raw_path_normalizes_to(name, authority));

        // Keep Catalog's established selected-entry diagnostics for the
        // ordinary central-authority case: the existing logical preflight
        // reports a local/central header mismatch. An exact authority paired
        // with an alias would not otherwise be visited as that authority, so
        // reject it here before collection can read or silently skip payload.
        // Paired aliases are decoys, not authorities. Reject only an exact
        // authority paired with an alias; ordinary central-exact mismatches
        // still flow through the existing logical-entry diagnostics below.
        if (local_exact && central_alias) || (central_exact && local_alias) {
            return Err(Error::InvalidBundle(format!(
                "semantic metadata authority has non-canonical or one-sided ZIP names: {}",
                String::from_utf8_lossy(authority)
            )));
        }
        if central_exact {
            return Ok(Some(authority));
        }
    }
    Ok(None)
}

fn legacy_raw_outer_prefix<'a>(archive: &'a ZipArchive<'_>, index_name: &str) -> Result<&'a [u8]> {
    let raw_name = archive
        .physical_entries()
        .find(|entry| entry.name() == index_name)
        .ok_or_else(|| {
            Error::InvalidBundle(format!(
                "legacy package index has no physical member: {index_name}"
            ))
        })?
        .raw_name();
    std::str::from_utf8(raw_name).map_err(|_error| {
        Error::InvalidBundle("legacy package index raw name is not UTF-8".to_owned())
    })?;
    raw_name.strip_suffix(b"Index.zip").ok_or_else(|| {
        Error::InvalidBundle("legacy package index raw name has an invalid suffix".to_owned())
    })
}

fn preflight_logical_entry(
    physical: &PhysicalEntry,
    logical_name: &[u8],
    limits: LogicalEntryLimits,
) -> Result<()> {
    let Some(maximum) = limits.maximum_for(logical_name) else {
        return Ok(());
    };
    let local = physical.local_header();
    let central = physical.central_header();
    if local.name.as_ref() != central.name.as_ref() {
        return Err(Error::InvalidBundle(format!(
            "canonical logical entry {} has mismatched local and central names",
            String::from_utf8_lossy(logical_name)
        )));
    }
    if local.compression_method != central.compression_method {
        return Err(Error::InvalidBundle(format!(
            "canonical logical entry {} has mismatched local and central compression methods",
            String::from_utf8_lossy(logical_name)
        )));
    }
    if local.flags != central.flags {
        return Err(Error::InvalidBundle(format!(
            "canonical logical entry {} has mismatched local and central flags",
            String::from_utf8_lossy(logical_name)
        )));
    }
    if !matches!(central.compression_method, 0 | 8) {
        return Err(Error::InvalidBundle(format!(
            "canonical logical entry {} uses unsupported ZIP compression",
            String::from_utf8_lossy(logical_name)
        )));
    }
    if physical.uncompressed_size() > maximum {
        return Err(Error::Limit {
            kind: crate::LimitKind::EntryBytes,
            observed: physical.uncompressed_size(),
            maximum,
        });
    }
    Ok(())
}

fn collect_flat(
    archive: &ZipArchive<'_>,
    source: &SharedBytes,
) -> Result<(Vec<Entry>, CatalogStorageRequirements)> {
    let mut entries = Vec::new();
    let mut seen = HashSet::new();
    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        push_entry(
            archive,
            source.clone(),
            entry,
            entry.name(),
            &mut entries,
            &mut seen,
        )?;
    }
    let storage = entry_collection_storage(&entries, entries.capacity(), &seen)?;
    Ok((entries, storage))
}

fn collect_semantic_flat(
    archive: &ZipArchive<'_>,
    source: &SharedBytes,
    logical_entry_limits: Option<LogicalEntryLimits>,
) -> Result<(Vec<Entry>, CatalogStorageRequirements)> {
    preflight_semantic_iwa_entries(archive, false)?;
    let mut entries = Vec::new();
    let mut seen = HashSet::new();
    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        let semantic_iwa = semantic_iwa_name(entry);
        if semantic_iwa.is_none()
            && !logical_entry_limits
                .is_some_and(|limits| limits.selects_metadata_authority(entry.raw_name()))
        {
            continue;
        }
        let normalized_name = if let Some(name) = semantic_iwa {
            name
        } else {
            std::str::from_utf8(entry.raw_name()).map_err(|_error| {
                Error::InvalidBundle("semantic metadata authority is not UTF-8".to_owned())
            })?
        };
        push_entry(
            archive,
            source.clone(),
            entry,
            normalized_name,
            &mut entries,
            &mut seen,
        )?;
    }
    let storage = entry_collection_storage(&entries, entries.capacity(), &seen)?;
    Ok((entries, storage))
}

fn collect_legacy(
    archive: &ZipArchive<'_>,
    index_name: &str,
    limits: Limits,
    source: &SharedBytes,
) -> Result<(Vec<Entry>, CatalogStorageRequirements)> {
    let prefix = index_name.strip_suffix("Index.zip").ok_or_else(|| {
        Error::InvalidBundle(format!("invalid legacy package index name: {index_name}"))
    })?;
    let index_entry = archive
        .physical_entries()
        .find(|entry| entry.name() == index_name)
        .ok_or_else(|| {
            Error::InvalidBundle(format!(
                "legacy package index has no physical member: {index_name}"
            ))
        })?;
    let declared_index_size = index_entry.uncompressed_size();
    let index_is_deflated = index_entry.central_header().compression_method == 8;
    limits.check_input_size(declared_index_size, "legacy iWork Index.zip")?;
    let index_data = archive.read(index_name)?;
    let index_size = u64::try_from(index_data.len()).map_err(|error| {
        Error::InvalidBundle(format!(
            "legacy iWork Index.zip length does not fit u64: {error}"
        ))
    })?;
    limits.check_input_size(index_size, "legacy iWork Index.zip")?;
    let index_source = SharedBytes::from_owned_vec(index_data);
    let index = ZipArchive::new_with_limits(index_source.as_ref(), limits).map_err(|error| {
        if matches!(&error, Error::Limit { .. }) {
            error
        } else {
            Error::InvalidBundle(format!("legacy package index: {error}"))
        }
    })?;
    let storage = index.storage_requirements()?.add_owned(
        index_source
            .as_ref()
            .len()
            .checked_add(usize::from(index_is_deflated))
            .ok_or_else(|| Error::InvalidBundle("legacy index storage overflow".to_owned()))?,
        2,
    )?;

    let mut entries = Vec::new();
    let mut seen = HashSet::new();
    for entry in index
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        if !crate::zip::is_iwa_name(entry.name()) {
            return Err(Error::InvalidBundle(format!(
                "legacy package index contains a non-IWA member: {}",
                entry.name()
            )));
        }
        push_entry(
            &index,
            index_source.clone(),
            entry,
            entry.name(),
            &mut entries,
            &mut seen,
        )?;
    }
    if entries.is_empty() {
        return Err(Error::InvalidBundle(format!(
            "legacy package index {index_name} contains no IWA components"
        )));
    }

    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        if entry.name() == index_name {
            continue;
        }
        let normalized = entry.name().strip_prefix(prefix).unwrap_or(entry.name());
        push_entry(
            archive,
            source.clone(),
            entry,
            normalized,
            &mut entries,
            &mut seen,
        )?;
    }
    let entry_storage = entry_collection_storage(&entries, entries.capacity(), &seen)?;
    Ok((entries, storage.add(entry_storage)?))
}

fn collect_semantic_legacy(
    archive: &ZipArchive<'_>,
    index_name: &str,
    limits: Limits,
    source: &SharedBytes,
    raw_prefix: &[u8],
    logical_entry_limits: Option<LogicalEntryLimits>,
) -> Result<(Vec<Entry>, CatalogStorageRequirements)> {
    let index_entry = archive
        .physical_entries()
        .find(|entry| entry.name() == index_name)
        .ok_or_else(|| {
            Error::InvalidBundle(format!(
                "legacy package index has no physical member: {index_name}"
            ))
        })?;
    preflight_semantic_container(index_entry, index_name)?;
    let declared_index_size = index_entry.uncompressed_size();
    let index_is_deflated = index_entry.central_header().compression_method == 8;
    limits.check_input_size(declared_index_size, "legacy iWork Index.zip")?;
    let index_data = archive.read_entry(index_entry)?;
    let index_size = u64::try_from(index_data.len()).map_err(|error| {
        Error::InvalidBundle(format!(
            "legacy iWork Index.zip length does not fit u64: {error}"
        ))
    })?;
    limits.check_input_size(index_size, "legacy iWork Index.zip")?;
    let index_source = SharedBytes::from_owned_vec(index_data);
    let index = ZipArchive::new_with_limits(index_source.as_ref(), limits).map_err(|error| {
        if matches!(&error, Error::Limit { .. }) {
            error
        } else {
            Error::InvalidBundle(format!("legacy package index: {error}"))
        }
    })?;
    let storage = index.storage_requirements()?.add_owned(
        index_source
            .as_ref()
            .len()
            .checked_add(usize::from(index_is_deflated))
            .ok_or_else(|| Error::InvalidBundle("legacy index storage overflow".to_owned()))?,
        2,
    )?;

    preflight_semantic_iwa_entries(&index, true)?;

    let mut entries = Vec::new();
    let mut seen = HashSet::new();
    for entry in index
        .physical_entries()
        .filter(|entry| !entry.is_directory())
    {
        let Some(name) = semantic_nested_iwa_name(entry) else {
            continue;
        };
        push_entry(
            &index,
            index_source.clone(),
            entry,
            name,
            &mut entries,
            &mut seen,
        )?;
    }
    if entries.is_empty() {
        return Err(Error::InvalidBundle(format!(
            "legacy package index {index_name} contains no IWA components"
        )));
    }

    for entry in archive
        .physical_entries()
        .filter(|entry| !entry.is_directory() && entry.name() != index_name)
    {
        let Some(logical_entry_limits) = logical_entry_limits else {
            continue;
        };
        let Some(logical_raw_name) = entry.raw_name().strip_prefix(raw_prefix) else {
            continue;
        };
        if !logical_entry_limits.selects_metadata_authority(logical_raw_name) {
            continue;
        }
        let normalized_name = std::str::from_utf8(logical_raw_name).map_err(|_error| {
            Error::InvalidBundle("semantic metadata authority is not UTF-8".to_owned())
        })?;
        push_entry(
            archive,
            source.clone(),
            entry,
            normalized_name,
            &mut entries,
            &mut seen,
        )?;
    }
    let entry_storage = entry_collection_storage(&entries, entries.capacity(), &seen)?;
    Ok((entries, storage.add(entry_storage)?))
}

/// Admit temporary normalized-name deduplication state and any slack in the
/// logical entry vector. The entry contents themselves remain the caller's
/// logical catalog responsibility; this report covers the source-side peak
/// where `seen` overlaps the retained entries while the catalog is built.
fn entry_collection_storage(
    entries: &[Entry],
    entries_capacity: usize,
    seen: &HashSet<String>,
) -> Result<CatalogStorageRequirements> {
    let map_slot_overhead = size_of::<usize>().saturating_mul(2).max(16);
    let seen_bytes = seen
        .capacity()
        .checked_mul(
            size_of::<String>()
                .checked_add(map_slot_overhead)
                .ok_or_else(|| Error::InvalidBundle("entry census overflow".to_owned()))?,
        )
        .and_then(|bytes| bytes.checked_mul(2))
        .and_then(|bytes| {
            seen.iter()
                .try_fold(bytes, |total, name| total.checked_add(name.capacity()))
        })
        .ok_or_else(|| Error::InvalidBundle("entry census overflow".to_owned()))?;
    let entry_slack = entries_capacity
        .checked_sub(entries.len())
        .and_then(|bytes| bytes.checked_mul(size_of::<Entry>()))
        .ok_or_else(|| Error::InvalidBundle("entry census overflow".to_owned()))?;
    let allocations = usize::from(seen.capacity() != 0)
        .checked_add(seen.iter().filter(|name| name.capacity() != 0).count())
        .and_then(|value| value.checked_add(usize::from(entry_slack != 0)))
        .ok_or_else(|| Error::InvalidBundle("entry allocation census overflow".to_owned()))?;
    let retained = seen_bytes
        .checked_add(entry_slack)
        .ok_or_else(|| Error::InvalidBundle("entry census overflow".to_owned()))?;
    let traversal = retained
        .checked_add(entries.len())
        .and_then(|value| value.checked_add(seen.len()))
        .ok_or_else(|| Error::InvalidBundle("entry traversal census overflow".to_owned()))?;
    Ok(CatalogStorageRequirements::from_parts(
        retained,
        traversal,
        allocations,
    ))
}

const fn is_semantic_metadata_authority(raw_name: &[u8]) -> bool {
    matches!(
        raw_name,
        b"Metadata/Properties.plist"
            | b"Metadata/BuildVersionHistory.plist"
            | b"Metadata/DocumentIdentifier"
    )
}

// No complete iWork signature grammar is owned by this crate. Keep physical
// changed patches unsigned-only by conservatively treating common signature
// member/path markers as provenance that needs an explicit policy.
const SIGNATURE_LIKE_NAME_MARKERS: &[&[u8]] = &[
    b"signature",
    b"signatures",
    b"signed",
    b"codesign",
    b"meta-inf/",
    b".sig",
    b".p7s",
    b".p7m",
    b".p7c",
    b".cms",
];

fn is_signature_like_name(name: &[u8]) -> bool {
    SIGNATURE_LIKE_NAME_MARKERS
        .iter()
        .any(|marker| contains_ascii_case_insensitive(name, marker))
}

fn contains_ascii_case_insensitive(value: &[u8], needle: &[u8]) -> bool {
    !needle.is_empty()
        && value
            .windows(needle.len())
            .any(|window| window.eq_ignore_ascii_case(needle))
}

fn is_semantic_irrelevant_payload(raw_name: &[u8]) -> bool {
    is_exact_portable_raw_name(raw_name)
        && (raw_name.starts_with(b"Data/") || raw_name.starts_with(b"Preview/"))
}

fn push_entry(
    archive: &ZipArchive<'_>,
    source: SharedBytes,
    physical: &PhysicalEntry,
    normalized_name: &str,
    entries: &mut Vec<Entry>,
    seen: &mut HashSet<String>,
) -> Result<()> {
    seen.try_reserve(1).map_err(|_error| Error::Allocation {
        resource: "package entry names",
        amount: 1,
    })?;
    if !seen.insert(normalized_name.to_owned()) {
        return Err(Error::InvalidBundle(format!(
            "duplicate package entry is ambiguous: {normalized_name}"
        )));
    }
    entries.try_reserve(1).map_err(|_error| Error::Allocation {
        resource: "package entries",
        amount: 1,
    })?;
    let raw_record = RawEntryRecord::new(source, physical);
    let metadata = EntryMetadata::new(physical);
    let data = archive.retained_payload(physical)?;
    entries.push(Entry::new(
        normalized_name,
        data,
        physical.raw_name().to_vec().into_boxed_slice(),
        metadata,
        raw_record,
        !physical.is_supported(),
    ));
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::io;
    use std::sync::atomic::{AtomicU64, AtomicUsize, Ordering};

    use litchi_core::SourceVersion;
    use litchi_iwa_core::{Archive, ArchiveObject, RawMessage, SnappyStream};
    use soapberry_zip::office::StreamingArchiveWriter;

    use super::*;

    #[derive(Debug)]
    struct TestSource {
        bytes: Arc<[u8]>,
        max_read: usize,
        reads: AtomicUsize,
        revision: AtomicU64,
        change_on_read: bool,
    }

    impl TestSource {
        fn new(bytes: Vec<u8>, max_read: usize, change_on_read: bool) -> Self {
            Self {
                bytes: bytes.into(),
                max_read,
                reads: AtomicUsize::new(0),
                revision: AtomicU64::new(0),
                change_on_read,
            }
        }
    }

    impl ReadAt for TestSource {
        fn len(&self) -> io::Result<u64> {
            u64::try_from(self.bytes.len())
                .map_err(|_error| io::Error::other("test source length overflow"))
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            self.reads.fetch_add(1, Ordering::Relaxed);
            if self.change_on_read {
                self.revision.store(1, Ordering::Relaxed);
            }
            let start = usize::try_from(offset)
                .map_err(|_error| io::Error::other("test source offset overflow"))?;
            let Some(input) = self.bytes.get(start..) else {
                return Ok(0);
            };
            let count = input.len().min(output.len()).min(self.max_read);
            output[..count].copy_from_slice(&input[..count]);
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            Ok(SourceVersion::new(
                41,
                self.revision.load(Ordering::Relaxed),
            ))
        }
    }

    fn zip(entries: &[(&str, &[u8])]) -> Result<Vec<u8>> {
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        for (name, data) in entries {
            writer.write_stored(name, data)?;
        }
        Ok(writer.finish_to_bytes()?)
    }

    fn semantic_iwa(identifier: u64) -> Result<Vec<u8>> {
        let archive = Archive {
            objects: vec![ArchiveObject::new(
                identifier,
                vec![RawMessage {
                    type_: 6_000,
                    data: vec![1, 2, 3],
                }],
                Default::default(),
            )?],
        };
        Ok(SnappyStream::compress(
            &archive.to_bytes(Default::default())?,
            Default::default(),
        )?)
    }

    fn push_u16(bytes: &mut Vec<u8>, value: u16) {
        bytes.extend_from_slice(&value.to_le_bytes());
    }

    fn push_u32(bytes: &mut Vec<u8>, value: u32) {
        bytes.extend_from_slice(&value.to_le_bytes());
    }

    fn checked_u16(value: usize) -> u16 {
        match u16::try_from(value) {
            Ok(converted) => converted,
            Err(error) => panic!("test ZIP field does not fit u16: {error}"),
        }
    }

    fn checked_u32(value: usize) -> u32 {
        match u32::try_from(value) {
            Ok(converted) => converted,
            Err(error) => panic!("test ZIP field does not fit u32: {error}"),
        }
    }

    fn physical_zip(method: u16) -> (Vec<u8>, usize, usize) {
        let name = b"Opaque/entry.bin";
        let data = b"opaque payload";
        let local_extra = b"\xaa\xbb\x03\0xyz";
        let central_extra = b"\xcc\xdd\x02\0\xfe\xed";
        let file_comment = b"entry-comment\0\xff";
        let archive_comment = b"archive-comment\0\xfe";
        let crc32 = soapberry_zip::crc32(data);
        let mut bytes = Vec::new();

        push_u32(&mut bytes, 0x0403_4b50);
        push_u16(&mut bytes, 20);
        push_u16(&mut bytes, 0x0800);
        push_u16(&mut bytes, method);
        push_u16(&mut bytes, 0x1234);
        push_u16(&mut bytes, 0x5678);
        push_u32(&mut bytes, crc32);
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u16(&mut bytes, checked_u16(name.len()));
        push_u16(&mut bytes, checked_u16(local_extra.len()));
        bytes.extend_from_slice(name);
        bytes.extend_from_slice(local_extra);
        bytes.extend_from_slice(data);

        let central_offset = bytes.len();
        push_u32(&mut bytes, 0x0201_4b50);
        push_u16(&mut bytes, 0x0314);
        push_u16(&mut bytes, 20);
        push_u16(&mut bytes, 0x0800);
        push_u16(&mut bytes, method);
        push_u16(&mut bytes, 0x9abc);
        push_u16(&mut bytes, 0xdef0);
        push_u32(&mut bytes, crc32);
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u16(&mut bytes, checked_u16(name.len()));
        push_u16(&mut bytes, checked_u16(central_extra.len()));
        push_u16(&mut bytes, checked_u16(file_comment.len()));
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u32(&mut bytes, 0);
        push_u32(&mut bytes, 0);
        bytes.extend_from_slice(name);
        bytes.extend_from_slice(central_extra);
        bytes.extend_from_slice(file_comment);
        let central_end = bytes.len();

        push_u32(&mut bytes, 0x0605_4b50);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 1);
        push_u16(&mut bytes, 1);
        push_u32(&mut bytes, checked_u32(central_end - central_offset));
        push_u32(&mut bytes, checked_u32(central_offset));
        push_u16(&mut bytes, checked_u16(archive_comment.len()));
        bytes.extend_from_slice(archive_comment);
        (bytes, central_offset, central_end)
    }

    fn raw_named_zip(
        local_name: &[u8],
        central_name: &[u8],
        local_method: u16,
        central_method: u16,
        data: &[u8],
    ) -> Vec<u8> {
        let crc32 = soapberry_zip::crc32(data);
        let mut bytes = Vec::new();
        push_u32(&mut bytes, 0x0403_4b50);
        push_u16(&mut bytes, 20);
        push_u16(&mut bytes, 0x0800);
        push_u16(&mut bytes, local_method);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u32(&mut bytes, crc32);
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u16(&mut bytes, checked_u16(local_name.len()));
        push_u16(&mut bytes, 0);
        bytes.extend_from_slice(local_name);
        bytes.extend_from_slice(data);

        let central_offset = bytes.len();
        push_u32(&mut bytes, 0x0201_4b50);
        push_u16(&mut bytes, 20);
        push_u16(&mut bytes, 20);
        push_u16(&mut bytes, 0x0800);
        push_u16(&mut bytes, central_method);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u32(&mut bytes, crc32);
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u32(&mut bytes, checked_u32(data.len()));
        push_u16(&mut bytes, checked_u16(central_name.len()));
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u32(&mut bytes, 0);
        push_u32(&mut bytes, 0);
        bytes.extend_from_slice(central_name);

        let central_size = bytes.len() - central_offset;
        push_u32(&mut bytes, 0x0605_4b50);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 1);
        push_u16(&mut bytes, 1);
        push_u32(&mut bytes, checked_u32(central_size));
        push_u32(&mut bytes, checked_u32(central_offset));
        push_u16(&mut bytes, 0);
        bytes
    }

    fn raw_named_entries(entries: &[(&[u8], &[u8], u16, u16, &[u8])]) -> Vec<u8> {
        let mut bytes = Vec::new();
        let mut offsets = Vec::new();
        for &(local_name, _central_name, local_method, _central_method, data) in entries {
            offsets.push(bytes.len());
            let crc32 = soapberry_zip::crc32(data);
            push_u32(&mut bytes, 0x0403_4b50);
            push_u16(&mut bytes, 20);
            push_u16(&mut bytes, 0x0800);
            push_u16(&mut bytes, local_method);
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0);
            push_u32(&mut bytes, crc32);
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u16(&mut bytes, checked_u16(local_name.len()));
            push_u16(&mut bytes, 0);
            bytes.extend_from_slice(local_name);
            bytes.extend_from_slice(data);
        }

        let central_offset = bytes.len();
        for (index, &(_local_name, central_name, _local_method, central_method, data)) in
            entries.iter().enumerate()
        {
            let crc32 = soapberry_zip::crc32(data);
            push_u32(&mut bytes, 0x0201_4b50);
            push_u16(&mut bytes, 20);
            push_u16(&mut bytes, 20);
            push_u16(&mut bytes, 0x0800);
            push_u16(&mut bytes, central_method);
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0);
            push_u32(&mut bytes, crc32);
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u16(&mut bytes, checked_u16(central_name.len()));
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0);
            push_u32(&mut bytes, 0);
            push_u32(&mut bytes, checked_u32(offsets[index]));
            bytes.extend_from_slice(central_name);
        }

        let central_size = bytes.len() - central_offset;
        push_u32(&mut bytes, 0x0605_4b50);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, checked_u16(entries.len()));
        push_u16(&mut bytes, checked_u16(entries.len()));
        push_u32(&mut bytes, checked_u32(central_size));
        push_u32(&mut bytes, checked_u32(central_offset));
        push_u16(&mut bytes, 0);
        bytes
    }

    fn physical_two_entry_zip() -> Vec<u8> {
        let entries = [
            (
                b"Untouched/a".as_slice(),
                b"keep this payload".as_slice(),
                b"".as_slice(),
                b"".as_slice(),
                b"".as_slice(),
            ),
            (
                b"Opaque/entry.bin".as_slice(),
                b"old payload".as_slice(),
                b"\xaa\xbb\x03\0xyz".as_slice(),
                b"\xcc\xdd\x02\0\xfe\xed".as_slice(),
                b"entry-comment\0\xff".as_slice(),
            ),
        ];
        let archive_comment = b"archive-comment\0\xfe";
        let mut bytes = Vec::new();
        let mut local_offsets = [0usize; 2];
        for (index, (name, data, local_extra, _central_extra, _comment)) in
            entries.iter().enumerate()
        {
            local_offsets[index] = bytes.len();
            let crc32 = soapberry_zip::crc32(data);
            push_u32(&mut bytes, 0x0403_4b50);
            push_u16(&mut bytes, 20);
            push_u16(&mut bytes, 0x0800);
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0x1234 + u16::try_from(index).unwrap_or(0));
            push_u16(&mut bytes, 0x5678);
            push_u32(&mut bytes, crc32);
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u16(&mut bytes, checked_u16(name.len()));
            push_u16(&mut bytes, checked_u16(local_extra.len()));
            bytes.extend_from_slice(name);
            bytes.extend_from_slice(local_extra);
            bytes.extend_from_slice(data);
        }

        let central_offset = bytes.len();
        for (index, (name, data, _local_extra, central_extra, comment)) in
            entries.iter().enumerate()
        {
            let crc32 = soapberry_zip::crc32(data);
            push_u32(&mut bytes, 0x0201_4b50);
            push_u16(&mut bytes, 0x0314);
            push_u16(&mut bytes, 20);
            push_u16(&mut bytes, 0x0800);
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0x9abc);
            push_u16(&mut bytes, 0xdef0);
            push_u32(&mut bytes, crc32);
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u32(&mut bytes, checked_u32(data.len()));
            push_u16(&mut bytes, checked_u16(name.len()));
            push_u16(&mut bytes, checked_u16(central_extra.len()));
            push_u16(&mut bytes, checked_u16(comment.len()));
            push_u16(&mut bytes, 0);
            push_u16(&mut bytes, 0);
            push_u32(&mut bytes, 0);
            push_u32(&mut bytes, checked_u32(local_offsets[index]));
            bytes.extend_from_slice(name);
            bytes.extend_from_slice(central_extra);
            bytes.extend_from_slice(comment);
        }
        let central_size = bytes.len() - central_offset;
        push_u32(&mut bytes, 0x0605_4b50);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 0);
        push_u16(&mut bytes, 2);
        push_u16(&mut bytes, 2);
        push_u32(&mut bytes, checked_u32(central_size));
        push_u32(&mut bytes, checked_u32(central_offset));
        push_u16(&mut bytes, checked_u16(archive_comment.len()));
        bytes.extend_from_slice(archive_comment);
        bytes
    }

    #[test]
    fn catalog_storage_requirements_include_nested_physical_census() -> Result<()> {
        let flat = Catalog::from_bytes(&physical_two_entry_zip(), Default::default())?;
        let flat_requirements = flat.storage_requirements();
        assert!(flat_requirements.retained_bytes() > 0);
        assert!(flat_requirements.traversal_bytes() > 0);
        assert!(flat_requirements.allocations() >= 2);

        let nested_index = zip(&[("Index/Document.iwa", b"nested component")])?;
        let nested_source = zip(&[("legacy.pages/Index.zip", nested_index.as_slice())])?;
        let nested = Catalog::from_bytes(&nested_source, Default::default())?;
        let nested_requirements = nested.storage_requirements();
        assert!(nested_requirements.retained_bytes() > flat_requirements.retained_bytes());
        assert!(nested_requirements.allocations() > flat_requirements.allocations());
        assert!(nested_requirements.traversal_bytes() > flat_requirements.traversal_bytes());
        Ok(())
    }

    #[test]
    fn nested_deflate_storage_keeps_the_reader_sentinel_and_arc_owner() -> Result<()> {
        let index = zip(&[("Index/Document.iwa", b"nested component")])?;
        let stored_source = zip(&[("legacy.pages/Index.zip", index.as_slice())])?;
        let mut deflated_writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        deflated_writer.write_deflated("legacy.pages/Index.zip", &index)?;
        let deflated_source = deflated_writer.finish_to_bytes()?;

        let stored =
            Catalog::from_bytes(&stored_source, Default::default())?.storage_requirements();
        let deflated =
            Catalog::from_bytes(&deflated_source, Default::default())?.storage_requirements();
        assert_eq!(
            deflated.retained_bytes(),
            stored
                .retained_bytes()
                .checked_add(1)
                .expect("nested payload sentinel")
        );
        assert_eq!(deflated.allocations(), stored.allocations());
        Ok(())
    }

    #[test]
    fn exact_artifacts_authorize_pointer_or_exact_bytes_but_not_fingerprints() {
        let source: Arc<[u8]> = b"exact package source".to_vec().into();
        let target: Arc<[u8]> = b"exact package target".to_vec().into();
        let mut artifacts = ExactArtifacts::new(Arc::clone(&source), target);

        assert!(artifacts.authorizes_source(&source));
        let equal_copy: Arc<[u8]> = source.as_ref().to_vec().into();
        assert!(!Arc::ptr_eq(&source, &equal_copy));
        assert!(artifacts.authorizes_source(&equal_copy));

        let tampered: Arc<[u8]> = b"tampered package source".to_vec().into();
        artifacts.source_fingerprint = diagnostic_fingerprint(&tampered);
        assert!(!artifacts.authorizes_source(&tampered));
    }

    #[test]
    fn exact_artifacts_clone_inverse_and_handoffs_share_allocations() {
        let source: Arc<[u8]> = b"source bytes".to_vec().into();
        let mut target: Arc<[u8]> = b"target bytes".to_vec().into();
        let artifacts = ExactArtifacts::new(Arc::clone(&source), Arc::clone(&target));

        assert!(Arc::get_mut(&mut target).is_none());
        let cloned = artifacts.clone();
        assert!(Arc::ptr_eq(&cloned.source(), &source));
        assert!(Arc::ptr_eq(&cloned.target(), &target));
        assert_eq!(cloned.source_fingerprint(), artifacts.source_fingerprint());
        assert_eq!(cloned.target_fingerprint(), artifacts.target_fingerprint());

        let inverse = artifacts.inverse();
        assert!(Arc::ptr_eq(&inverse.source(), &target));
        assert!(Arc::ptr_eq(&inverse.target(), &source));
        assert_eq!(inverse.source_fingerprint(), artifacts.target_fingerprint());
        assert_eq!(inverse.target_fingerprint(), artifacts.source_fingerprint());
    }

    #[test]
    fn exact_artifacts_retain_owned_vector_buffers_through_inverse() {
        let source = b"owned source bytes".to_vec();
        let target = b"owned target bytes".to_vec();
        let source_pointer = source.as_ptr();
        let target_pointer = target.as_ptr();
        let source = SharedBytes::from_owned_vec(source);
        let target = SharedBytes::from_owned_vec(target);
        let artifacts = OwnedExactArtifacts::new(source.clone(), target.clone());

        assert!(artifacts.authorizes_owner(&source));
        assert_eq!(artifacts.source_owner().as_ref().as_ptr(), source_pointer);
        assert_eq!(artifacts.target_owner().as_ref().as_ptr(), target_pointer);
        let inverse = artifacts.inverse();
        assert_eq!(inverse.source_owner().as_ref().as_ptr(), target_pointer);
        assert_eq!(inverse.target_owner().as_ref().as_ptr(), source_pointer);
    }

    #[test]
    fn exact_artifacts_byte_noop_requires_exact_equality() {
        let shared: Arc<[u8]> = b"same bytes".to_vec().into();
        let shared_pair = ExactArtifacts::new(Arc::clone(&shared), Arc::clone(&shared));
        assert!(shared_pair.is_byte_noop());

        let equal_copy: Arc<[u8]> = shared.as_ref().to_vec().into();
        let equal_pair = ExactArtifacts::new(Arc::clone(&shared), equal_copy);
        assert!(equal_pair.is_byte_noop());

        let changed: Arc<[u8]> = b"same bytez".to_vec().into();
        let changed_pair = ExactArtifacts::new(shared, changed);
        assert!(!changed_pair.is_byte_noop());
        let debug = format!("{changed_pair:?}");
        assert!(!debug.contains("same bytes"));
        assert!(!debug.contains("same bytez"));
    }

    #[test]
    fn reassembly_patch_applies_inverts_and_rejects_foreign_sources()
    -> std::result::Result<(), ReassemblyPatchError> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let patch = catalog.reassemble_to_patch(
            &[EntryEdit::new(
                "Opaque/entry.bin",
                b"patched physical payload",
            )],
            Limits::default(),
        )?;
        assert!(!patch.is_noop());

        let target = patch.apply(&bytes)?;
        let target_catalog = Catalog::from_bytes(&target, Default::default())?;
        let source_entries = catalog.iter().collect::<Vec<_>>();
        let target_entries = target_catalog.iter().collect::<Vec<_>>();
        assert_eq!(target_entries.len(), source_entries.len());
        assert_eq!(target_entries[0].data(), source_entries[0].data());
        assert_eq!(
            target_entries[0].raw_record().local_record(),
            source_entries[0].raw_record().local_record()
        );
        assert_eq!(
            target_entries[0].raw_record().central_directory_record(),
            source_entries[0].raw_record().central_directory_record()
        );
        assert_eq!(target_entries[1].data(), b"patched physical payload");

        let inverse = patch.inverse();
        assert_eq!(inverse.apply(&target)?, bytes);
        assert_eq!(inverse.inverse(), patch);
        assert!(matches!(
            patch.apply(b"foreign package source"),
            Err(ReassemblyPatchError::Conflict)
        ));

        let no_op = catalog.reassemble_to_patch(&[], Limits::default())?;
        assert!(no_op.is_noop());
        assert_eq!(no_op.apply(&bytes)?, bytes);
        let catalog_owner = catalog.source_owner();
        let no_op_source = no_op.artifacts.source_owner();
        let no_op_target = no_op.artifacts.target_owner();
        assert!(SharedBytes::ptr_eq(&catalog_owner, &no_op_source));
        assert!(SharedBytes::ptr_eq(&no_op_source, &no_op_target));
        assert_eq!(no_op_source.as_ref(), bytes.as_slice());
        assert_eq!(no_op_target.as_ref(), bytes.as_slice());
        assert_eq!(
            no_op_source.as_ref().as_ptr(),
            catalog_owner.as_ref().as_ptr()
        );
        let no_op_inverse = no_op.inverse();
        assert!(SharedBytes::ptr_eq(
            &no_op_inverse.artifacts.source_owner(),
            &no_op_source
        ));
        assert!(SharedBytes::ptr_eq(
            &no_op_inverse.artifacts.target_owner(),
            &no_op_target
        ));
        Ok(())
    }

    #[test]
    fn reassembly_patch_preserves_typed_refusals() -> std::result::Result<(), ReassemblyPatchError>
    {
        let (opaque_bytes, _, _) = physical_zip(99);
        let opaque_catalog = Catalog::from_bytes(&opaque_bytes, Default::default())?;
        assert!(matches!(
            opaque_catalog.reassemble_to_patch(
                &[EntryEdit::new("Opaque/entry.bin", b"cannot edit")],
                Limits::default()
            ),
            Err(ReassemblyPatchError::SignedSourceRequiresExplicitPolicy)
        ));
        let opaque_no_op = opaque_catalog.reassemble_to_patch(&[], Limits::default())?;
        assert!(opaque_no_op.is_noop());
        assert_eq!(opaque_no_op.apply(&opaque_bytes)?, opaque_bytes);

        let index = zip(&[("Index/Document.iwa", b"iwa")])?;
        let legacy = zip(&[
            ("legacy.pages/Index.zip", index.as_slice()),
            ("legacy.pages/Data/a", b"a"),
        ])?;
        let legacy_catalog = Catalog::from_bytes(&legacy, Default::default())?;
        assert!(matches!(
            legacy_catalog.reassemble_with_deletions_to_patch(
                &[],
                &["Data/a"],
                Limits::default()
            ),
            Err(ReassemblyPatchError::Archive(Error::Reassembly(message)))
                if message.contains("legacy nested Index.zip")
        ));

        let signature_like = zip(&[
            ("Index/Document.iwa", b"iwa"),
            ("Metadata/signature.sig", b"signature bytes"),
            ("Data/plain", b"plain"),
        ])?;
        let signature_catalog = Catalog::from_bytes(&signature_like, Default::default())?;
        let signature_no_op = signature_catalog.reassemble_to_patch(&[], Limits::default())?;
        assert!(signature_no_op.is_noop());
        assert_eq!(signature_no_op.apply(&signature_like)?, signature_like);
        assert!(matches!(
            signature_catalog.reassemble_to_patch(
                &[EntryEdit::new("Data/plain", b"changed")],
                Limits::default()
            ),
            Err(ReassemblyPatchError::SignedSourceRequiresExplicitPolicy)
        ));
        Ok(())
    }

    #[test]
    fn preserves_flat_entry_order_and_payloads() -> Result<()> {
        let bytes = zip(&[("Metadata/a", b"a"), ("Index/Document.iwa", b"iwa")])?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        assert_eq!(
            catalog.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Metadata/a", "Index/Document.iwa"]
        );
        assert_eq!(catalog.iter().next().map(Entry::data), Some(&b"a"[..]));
        Ok(())
    }

    #[test]
    fn logical_entry_profile_checks_declared_sizes_before_entry_read() -> Result<()> {
        for authority in [
            "Metadata/Properties.plist",
            "Metadata/BuildVersionHistory.plist",
            "Metadata/DocumentIdentifier",
        ] {
            let exact = vec![b'x'; LogicalEntryLimits::MAX_SEMANTIC_METADATA_BYTES as usize];
            let accepted = zip(&[(authority, &exact)])?;
            crate::zip::reset_test_entry_read_count();
            let catalog = Catalog::__from_bytes_with_logical_entry_limits(
                &accepted,
                Limits::default(),
                LogicalEntryLimits::PAGES_METADATA,
            )?;
            assert_eq!(
                catalog.iter().next().map(Entry::data),
                Some(exact.as_slice())
            );
            assert_eq!(crate::zip::test_entry_read_count(), 1);

            let one_over = vec![b'x'; exact.len() + 1];
            let rejected = zip(&[(authority, &one_over)])?;
            crate::zip::reset_test_entry_read_count();
            assert!(matches!(
                Catalog::__from_bytes_with_logical_entry_limits(
                    &rejected,
                    Limits::default(),
                    LogicalEntryLimits::PAGES_METADATA,
                ),
                Err(Error::Limit {
                    kind: crate::LimitKind::EntryBytes,
                    observed,
                    maximum,
                }) if observed == one_over.len() as u64
                    && maximum == LogicalEntryLimits::MAX_SEMANTIC_METADATA_BYTES
            ));
            assert_eq!(
                crate::zip::test_entry_read_count(),
                0,
                "oversized {authority} must fail from PhysicalEntry before read_entry"
            );
        }
        Ok(())
    }

    #[test]
    fn pages_metadata_profile_does_not_promote_raw_normalization_near_names() -> Result<()> {
        for raw_name in [
            b"Metadata\\Properties.plist".as_slice(),
            b"/Metadata/Properties.plist",
            b"Metadata//Properties.plist",
            b"Metadata/./Properties.plist",
            b"Metadata/x/../Properties.plist",
        ] {
            let bytes = raw_named_zip(raw_name, raw_name, 0, 0, b"decoy");
            let archive = ZipArchive::new_with_limits(&bytes, Limits::default())?;
            preflight_flat_logical_entries(&archive, LogicalEntryLimits::PAGES_METADATA)?;
            crate::zip::reset_test_entry_read_count();
            let catalog = Catalog::__from_bytes_with_logical_entry_limits(
                &bytes,
                Limits::default(),
                LogicalEntryLimits::PAGES_METADATA,
            )?;
            assert!(
                catalog
                    .__pages_metadata_sidecars()?
                    .properties_plist()
                    .is_none()
            );
        }
        Ok(())
    }

    #[test]
    fn pages_metadata_profile_refuses_selected_header_mismatches_before_read() -> Result<()> {
        let authority = b"Metadata/Properties.plist";
        let local_near_name = b"Metadata/Properties.plisX";
        let name_mismatch = raw_named_zip(local_near_name, authority, 0, 0, b"properties");
        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &name_mismatch,
                Limits::default(),
                LogicalEntryLimits::PAGES_METADATA,
            ),
            Err(Error::InvalidBundle(message))
                if message.contains("mismatched local and central names")
        ));
        assert_eq!(crate::zip::test_entry_read_count(), 0);

        let central_near_name = raw_named_zip(authority, local_near_name, 0, 0, b"properties");
        crate::zip::reset_test_entry_read_count();
        let catalog = Catalog::__from_bytes_with_logical_entry_limits(
            &central_near_name,
            Limits::default(),
            LogicalEntryLimits::PAGES_METADATA,
        )?;
        assert!(catalog.is_empty());
        assert_eq!(
            crate::zip::test_entry_read_count(),
            0,
            "a non-alias central near-name remains outside the selected authority"
        );

        let central_alias_name = b"Metadata\\Properties.plist";
        let central_alias = raw_named_zip(authority, central_alias_name, 0, 0, b"properties");
        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &central_alias,
                Limits::default(),
                LogicalEntryLimits::PAGES_METADATA,
            ),
            Err(Error::InvalidBundle(message))
                if message.contains("semantic metadata authority has non-canonical or one-sided ZIP names")
        ));
        assert_eq!(crate::zip::test_entry_read_count(), 0);

        let method_mismatch = raw_named_zip(authority, authority, 99, 0, b"properties");
        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &method_mismatch,
                Limits::default(),
                LogicalEntryLimits::PAGES_METADATA,
            ),
            Err(Error::InvalidBundle(message))
                if message.contains("mismatched local and central compression methods")
        ));
        assert_eq!(crate::zip::test_entry_read_count(), 0);

        let flag_mismatch = with_local_central_flag_mismatch(raw_named_zip(
            authority,
            authority,
            0,
            0,
            b"properties",
        ))?;
        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &flag_mismatch,
                Limits::default(),
                LogicalEntryLimits::PAGES_METADATA,
            ),
            Err(Error::InvalidBundle(message))
                if message.contains("mismatched local and central flags")
        ));
        assert_eq!(crate::zip::test_entry_read_count(), 0);
        Ok(())
    }

    // Set the data-descriptor flag in the local header only.
    fn with_local_central_flag_mismatch(mut bytes: Vec<u8>) -> Result<Vec<u8>> {
        let central = bytes
            .windows(4)
            .position(|window| window == b"PK\x01\x02")
            .ok_or_else(|| Error::InvalidBundle("central test record is missing".to_owned()))?;
        bytes[6..8].copy_from_slice(&0x0008_u16.to_le_bytes());
        bytes[central + 8..central + 10].copy_from_slice(&0_u16.to_le_bytes());
        Ok(bytes)
    }

    #[test]
    fn semantic_profile_reads_only_exact_iwa_and_three_sidecars_in_modern_zip() -> Result<()> {
        let document = semantic_iwa(1)?;
        let metadata = semantic_iwa(2)?;
        let entries: [(&str, &[u8]); 8] = [
            ("Index/Document.iwa", &document),
            ("Index/Metadata.iwa", &metadata),
            ("Metadata/Properties.plist", b"properties"),
            ("Metadata/BuildVersionHistory.plist", b"history"),
            ("Metadata/DocumentIdentifier", b"identifier"),
            ("Data/asset.bin", b"asset"),
            ("Data/not-a-component.iwa", &metadata),
            ("Preview/preview.jpg", b"preview"),
        ];
        let bytes = zip(&entries)?;

        let shared: Arc<[u8]> = bytes.clone().into();
        crate::zip::reset_test_entry_read_count();
        let semantic = Catalog::__from_shared_bytes_with_logical_entry_limits(
            Arc::clone(&shared),
            Limits::default(),
            LogicalEntryLimits::SEMANTIC_METADATA,
        )?;
        assert_eq!(
            crate::zip::test_entry_read_count(),
            5,
            "selective Keynote-style metadata open must not read media"
        );
        assert!(Arc::ptr_eq(&shared, &semantic.shared_source()));
        assert_eq!(
            semantic.iter().map(Entry::name).collect::<Vec<_>>(),
            [
                "Index/Document.iwa",
                "Index/Metadata.iwa",
                "Metadata/Properties.plist",
                "Metadata/BuildVersionHistory.plist",
                "Metadata/DocumentIdentifier",
            ]
        );
        assert!(!semantic.source_is_exact());
        assert_eq!(semantic.source_provenance(), SourceProvenance::SemanticZip);

        crate::zip::reset_test_entry_read_count();
        let generic = Catalog::from_shared_bytes(Arc::clone(&shared), Limits::default())?;
        assert_eq!(crate::zip::test_entry_read_count(), 8);
        assert_eq!(generic.len(), 8);
        assert!(generic.source_is_exact());
        Ok(())
    }

    #[test]
    fn semantic_components_profile_reads_no_sidecars() -> Result<()> {
        let document = semantic_iwa(1)?;
        let entries: [(&str, &[u8]); 5] = [
            ("Index/Document.iwa", &document),
            ("Metadata/Properties.plist", b"properties"),
            ("Metadata/BuildVersionHistory.plist", b"history"),
            ("Metadata/DocumentIdentifier", b"identifier"),
            ("Data/asset.bin", b"asset"),
        ];
        let bytes = zip(&entries)?;

        crate::zip::reset_test_entry_read_count();
        let catalog = Catalog::__from_bytes_with_logical_entry_limits(
            &bytes,
            Limits::default(),
            LogicalEntryLimits::SEMANTIC_COMPONENTS,
        )?;
        assert_eq!(crate::zip::test_entry_read_count(), 1);
        assert_eq!(
            catalog.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Index/Document.iwa"]
        );
        assert!(
            catalog
                .__semantic_metadata_sidecars()?
                .properties_plist()
                .is_none()
        );
        Ok(())
    }

    #[test]
    fn keynote_properties_profile_reads_only_iwa_and_properties() -> Result<()> {
        let document = semantic_iwa(1)?;
        let entries: [(&str, &[u8]); 7] = [
            ("Index/Document.iwa", &document),
            ("Metadata/Properties.plist", b"properties"),
            ("Metadata/BuildVersionHistory.plist", b"ignored history"),
            ("Metadata/DocumentIdentifier", b"ignored identifier"),
            ("Data/asset.bin", b"asset"),
            ("Data/not-a-component.iwa", &document),
            ("Preview/preview.jpg", b"preview"),
        ];
        let bytes = zip(&entries)?;

        crate::zip::reset_test_entry_read_count();
        let catalog = Catalog::__from_bytes_with_logical_entry_limits(
            &bytes,
            Limits::default(),
            LogicalEntryLimits::SEMANTIC_PROPERTIES,
        )?;
        assert_eq!(crate::zip::test_entry_read_count(), 2);
        assert_eq!(
            catalog.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Index/Document.iwa", "Metadata/Properties.plist"]
        );
        Ok(())
    }

    #[test]
    fn semantic_profile_reads_only_nested_iwa_and_prefixed_sidecars_in_legacy_zip() -> Result<()> {
        let document = semantic_iwa(1)?;
        let metadata = semantic_iwa(2)?;
        let index = zip(&[
            ("Index/Document.iwa", document.as_slice()),
            ("Index/Metadata.iwa", metadata.as_slice()),
            ("Data/not-a-component.iwa", metadata.as_slice()),
        ])?;
        let outer_entries: [(&str, &[u8]); 6] = [
            ("legacy.pages/Index.zip", &index),
            ("legacy.pages/Metadata/Properties.plist", b"properties"),
            (
                "legacy.pages/Metadata/BuildVersionHistory.plist",
                b"history",
            ),
            ("legacy.pages/Metadata/DocumentIdentifier", b"identifier"),
            ("legacy.pages/Data/asset.bin", b"asset"),
            ("legacy.pages/Preview/preview.jpg", b"preview"),
        ];
        let bytes = zip(&outer_entries)?;

        crate::zip::reset_test_entry_read_count();
        let semantic = Catalog::__from_bytes_with_logical_entry_limits(
            &bytes,
            Limits::default(),
            LogicalEntryLimits::SEMANTIC_METADATA,
        )?;
        assert_eq!(crate::zip::test_entry_read_count(), 6);
        assert_eq!(semantic.len(), 5);
        assert!(!semantic.source_is_exact());
        assert_eq!(
            semantic.source_provenance(),
            SourceProvenance::LegacySemanticZip
        );

        crate::zip::reset_test_entry_read_count();
        let generic = Catalog::from_bytes(&bytes, Default::default())?;
        assert_eq!(crate::zip::test_entry_read_count(), 8);
        assert_eq!(generic.len(), 8);
        assert_eq!(generic.source_provenance(), SourceProvenance::LegacyZip);
        Ok(())
    }

    #[test]
    fn semantic_profile_skips_irrelevant_opaque_and_refuses_selected_opaque_before_read()
    -> Result<()> {
        for name in [b"Data/opaque.bin".as_slice(), b"Preview/opaque.jpg"] {
            let irrelevant = raw_named_zip(name, name, 99, 99, b"opaque");
            crate::zip::reset_test_entry_read_count();
            let catalog = Catalog::__from_bytes_with_logical_entry_limits(
                &irrelevant,
                Limits::default(),
                LogicalEntryLimits::SEMANTIC_METADATA,
            )?;
            assert!(catalog.is_empty());
            assert_eq!(crate::zip::test_entry_read_count(), 0);
        }

        let selected = raw_named_zip(
            b"Index/Document.iwa",
            b"Index/Document.iwa",
            99,
            99,
            b"opaque",
        );
        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &selected,
                Limits::default(),
                LogicalEntryLimits::SEMANTIC_COMPONENTS,
            ),
            Err(Error::InvalidBundle(message)) if message.contains("unsupported ZIP compression")
        ));
        assert_eq!(crate::zip::test_entry_read_count(), 0);
        Ok(())
    }

    #[test]
    fn semantic_profile_batch_preflights_late_iwa_before_any_component_read() -> Result<()> {
        let inner = raw_named_entries(&[
            (
                b"Index/Document.iwa",
                b"Index/Document.iwa",
                0,
                0,
                b"document",
            ),
            (
                b"Index/Metadata.iwa",
                b"Index/Metadata.iwa",
                99,
                99,
                b"metadata",
            ),
        ]);

        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &inner,
                Limits::default(),
                LogicalEntryLimits::SEMANTIC_COMPONENTS,
            ),
            Err(Error::InvalidBundle(message)) if message.contains("unsupported ZIP compression")
        ));
        assert_eq!(crate::zip::test_entry_read_count(), 0);

        let outer = zip(&[("legacy.pages/Index.zip", inner.as_slice())])?;
        crate::zip::reset_test_entry_read_count();
        assert!(matches!(
            Catalog::__from_bytes_with_logical_entry_limits(
                &outer,
                Limits::default(),
                LogicalEntryLimits::SEMANTIC_COMPONENTS,
            ),
            Err(Error::InvalidBundle(message)) if message.contains("unsupported ZIP compression")
        ));
        assert_eq!(
            crate::zip::test_entry_read_count(),
            1,
            "legacy detection must read only the selected Index.zip container"
        );
        Ok(())
    }

    #[test]
    fn semantic_detection_reads_only_the_exact_modern_root() -> Result<()> {
        let document = semantic_iwa(1)?;
        let bytes = raw_named_entries(&[
            (
                b"Index/Document.iwa",
                b"Index/Document.iwa",
                0,
                0,
                document.as_slice(),
            ),
            (
                b"Index/Foreign-local.iwa",
                b"Index/Foreign.iwa",
                99,
                0,
                b"corrupt foreign payload",
            ),
            (
                b"Index/Opaque.iwa",
                b"Index/Opaque.iwa",
                99,
                99,
                b"opaque foreign payload",
            ),
            (
                b"Index/nested/Slide.iwa",
                b"Index/nested/Slide.iwa",
                0,
                0,
                b"corrupt nested basename decoy",
            ),
        ]);

        crate::zip::reset_test_entry_read_count();
        let root = crate::inspect_semantic_detection_root(&bytes, Limits::default())?;
        assert!(root.has_iwa_components());
        assert!(!root.has_keynote_components());
        assert!(root.document().is_some());
        assert_eq!(crate::zip::test_entry_read_count(), 1);
        Ok(())
    }

    #[test]
    fn semantic_detection_reads_only_the_legacy_container_and_root() -> Result<()> {
        let document = semantic_iwa(1)?;
        let index = raw_named_entries(&[
            (b"Document.iwa", b"Document.iwa", 0, 0, document.as_slice()),
            (
                b"Foreign-local.iwa",
                b"Foreign.iwa",
                99,
                0,
                b"corrupt foreign payload",
            ),
            (
                b"Opaque.iwa",
                b"Opaque.iwa",
                99,
                99,
                b"opaque foreign payload",
            ),
            (
                b"nested/TemplateSlide.iwa",
                b"nested/TemplateSlide.iwa",
                0,
                0,
                b"corrupt nested basename decoy",
            ),
        ]);
        let bytes = zip(&[("legacy.pages/Index.zip", index.as_slice())])?;

        crate::zip::reset_test_entry_read_count();
        let root = crate::inspect_semantic_detection_root(&bytes, Limits::default())?;
        assert!(root.has_iwa_components());
        assert!(!root.has_keynote_components());
        assert!(root.document().is_some());
        assert_eq!(crate::zip::test_entry_read_count(), 2);
        Ok(())
    }

    #[test]
    fn semantic_detection_does_not_gather_high_count_non_root_names() -> Result<()> {
        let document = semantic_iwa(1)?;
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        writer.write_stored("Index/Document.iwa", &document)?;
        for index in 0..1_024 {
            writer.write_stored(&format!("Index/Foreign-{index}.iwa"), b"corrupt")?;
        }
        let bytes = writer.finish_to_bytes()?;

        crate::zip::reset_test_entry_read_count();
        let root = crate::inspect_semantic_detection_root(&bytes, Limits::default())?;
        assert!(root.document().is_some());
        assert_eq!(crate::zip::test_entry_read_count(), 1);
        Ok(())
    }

    #[test]
    fn semantic_detection_refuses_root_and_nested_index_raw_aliases() -> Result<()> {
        let document = semantic_iwa(1)?;
        for alias in [
            b"Index//Document.iwa".as_slice(),
            b"Index/./Document.iwa",
            b"Index\\Document.iwa",
        ] {
            let bytes = raw_named_zip(alias, alias, 0, 0, &document);
            assert!(matches!(
                crate::inspect_semantic_detection_root(&bytes, Limits::default()),
                Err(Error::InvalidBundle(message))
                    if message.contains("non-canonical raw Document.iwa authority")
            ));
        }

        let index = zip(&[("Document.iwa", document.as_slice())])?;
        for alias in [
            b"legacy.pages/./Index.zip".as_slice(),
            b"legacy.pages\\Index.zip",
        ] {
            let bytes = raw_named_zip(alias, alias, 0, 0, &index);
            assert!(matches!(
                crate::inspect_semantic_detection_root(&bytes, Limits::default()),
                Err(Error::InvalidBundle(message))
                    if message.contains("non-canonical raw Index.zip authority")
            ));
        }

        let duplicate_root = raw_named_entries(&[
            (
                b"Index/Document.iwa",
                b"Index/Document.iwa",
                0,
                0,
                document.as_slice(),
            ),
            (
                b"Index/Document.iwa",
                b"Index/Document.iwa",
                0,
                0,
                document.as_slice(),
            ),
        ]);
        let duplicate_result =
            crate::inspect_semantic_detection_root(&duplicate_root, Limits::default());
        assert!(duplicate_result.is_err());

        let mixed = zip(&[
            ("Index/Document.iwa", document.as_slice()),
            ("legacy.pages/Index.zip", index.as_slice()),
        ])?;
        assert!(matches!(
            crate::inspect_semantic_detection_root(&mixed, Limits::default()),
            Err(Error::InvalidBundle(message)) if message.contains("mixes direct IWA")
        ));
        Ok(())
    }

    #[test]
    fn writes_flat_entry_order_and_payloads_without_exposing_zip_types() -> Result<()> {
        let entries: [(&str, &[u8]); 2] = [("Metadata/a", b"a"), ("Index/Document.iwa", b"opaque")];
        let bytes = to_bytes(entries.iter().copied(), Limits::default())?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        assert_eq!(
            catalog
                .into_iter()
                .map(Entry::into_parts)
                .collect::<Vec<_>>(),
            [
                ("Metadata/a".to_owned(), b"a".to_vec()),
                ("Index/Document.iwa".to_owned(), b"opaque".to_vec()),
            ]
        );
        Ok(())
    }

    #[test]
    fn exact_copy_admits_output_before_allocation_or_writing() -> Result<()> {
        let (source, _, _) = physical_zip(0);
        let catalog = Catalog::from_bytes(&source, Limits::default())?;
        let maximum = source.len() as u64 - 1;
        let limits = Limits::new(maximum, 100, 1_000, 10_000, 10_000)?;
        let mut sink = b"untouched".to_vec();
        assert!(
            matches!(catalog.write_to(&mut sink, limits), Err(Error::Limit {
            kind: crate::LimitKind::OutputBytes, observed, maximum: bound,
        }) if observed == source.len() as u64 && bound == maximum)
        );
        assert_eq!(sink, b"untouched");
        assert!(matches!(catalog.to_bytes(limits), Err(Error::Limit {
            kind: crate::LimitKind::OutputBytes, observed, maximum: bound,
        }) if observed == source.len() as u64 && bound == maximum));
        assert_eq!(catalog.to_bytes(Limits::default())?, source);
        Ok(())
    }

    #[test]
    fn preserves_physical_metadata_and_exact_noop_bytes() -> Result<()> {
        let (bytes, central_offset, central_end) = physical_zip(0);
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let entry = catalog.iter().next().ok_or_else(|| {
            Error::InvalidBundle("physical metadata test produced no entry".to_owned())
        })?;

        assert!(!entry.is_opaque());
        assert_eq!(entry.raw_name(), b"Opaque/entry.bin");
        assert_eq!(entry.data(), b"opaque payload");
        assert_eq!(entry.metadata().local().flags(), 0x0800);
        assert_eq!(entry.metadata().central().flags(), 0x0800);
        assert_eq!(entry.metadata().local().compression_method(), 0);
        assert_eq!(entry.metadata().central().compression_method(), 0);
        assert_eq!(entry.metadata().local().last_modified().time(), 0x1234);
        assert_eq!(entry.metadata().local().last_modified().date(), 0x5678);
        assert_eq!(entry.metadata().central().last_modified().time(), 0x9abc);
        assert_eq!(entry.metadata().central().last_modified().date(), 0xdef0);
        assert_eq!(entry.metadata().local().extra(), b"\xaa\xbb\x03\0xyz");
        assert_eq!(
            entry.metadata().central().extra(),
            b"\xcc\xdd\x02\0\xfe\xed"
        );
        assert_eq!(entry.metadata().central().comment(), b"entry-comment\0\xff");
        assert_eq!(entry.raw_record().local_record(), &bytes[..central_offset]);
        assert_eq!(
            entry.raw_record().central_directory_record(),
            &bytes[central_offset..central_end]
        );
        assert_eq!(entry.raw_record().compressed_data(), b"opaque payload");
        assert_eq!(catalog.to_bytes(Default::default())?, bytes);
        let mut streamed = Vec::new();
        catalog.write_to(&mut streamed, Default::default())?;
        assert_eq!(streamed, bytes);
        Ok(())
    }

    #[test]
    fn accepts_shared_source_without_copying_input() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(0);
        let source: Arc<[u8]> = bytes.into();
        let catalog = Catalog::from_shared_bytes(source.clone(), Default::default())?;

        assert!(Arc::ptr_eq(
            &source,
            &catalog
                .source
                .shared_slice()
                .expect("shared ingress keeps its Arc<[u8]> owner")
        ));
        assert_eq!(catalog.len(), 1);
        Ok(())
    }

    #[test]
    fn accepts_owned_source_without_copying_payload_buffer() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(0);
        let original_pointer = bytes.as_ptr();
        let original_capacity = bytes.capacity();
        let catalog = Catalog::from_owned_bytes_with_limits(bytes, Limits::default())?;
        let owner = catalog.source_owner();

        assert_eq!(owner.as_ref().as_ptr(), original_pointer);
        assert!(original_capacity >= owner.as_ref().len());
        assert_eq!(catalog.source_bytes().as_ptr(), original_pointer);
        assert!(SharedBytes::ptr_eq(&owner, &catalog.source_owner()));
        assert_eq!(catalog.len(), 1);
        Ok(())
    }

    #[test]
    fn shared_source_respects_input_limits() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(0);
        let source: Arc<[u8]> = bytes.into();
        let limits = Limits::new(1, 10, 100, 100, 100)?;

        assert!(matches!(
            Catalog::from_shared_bytes(source, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::InputBytes,
                ..
            })
        ));
        Ok(())
    }

    #[test]
    fn borrowed_source_respects_input_limits_before_copying() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(0);
        let limits = Limits::new(1, 10, 100, 100, 100)?;

        assert!(matches!(
            Catalog::from_bytes(&bytes, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::InputBytes,
                ..
            })
        ));
        Ok(())
    }

    #[test]
    fn stored_entries_share_verified_source_ranges() -> Result<()> {
        let mut bytes = zip(&[("Data/a", b"stored payload"), ("Data/b", b"")])?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        for entry in catalog.iter() {
            assert!(std::ptr::eq(
                entry.data(),
                entry.raw_record().compressed_data()
            ));
            assert!(matches!(entry.payload(), EntryPayload::Decoded(data) if data == entry.data()));
        }
        assert_eq!(catalog.to_bytes(Default::default())?, bytes);
        let index = bytes
            .windows(6)
            .position(|window| window == b"stored")
            .unwrap();
        bytes[index] ^= 1;
        assert!(Catalog::from_bytes(&bytes, Default::default()).is_err());
        Ok(())
    }

    #[test]
    fn shared_source_preserves_opaque_zip_bytes_exactly() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(99);
        let source: Arc<[u8]> = bytes.into();
        let catalog = Catalog::from_shared_bytes(source.clone(), Default::default())?;
        let entry = catalog.iter().next().ok_or_else(|| {
            Error::InvalidBundle("shared source test produced no entry".to_owned())
        })?;

        assert!(entry.is_opaque());
        assert_eq!(entry.raw_record().compressed_data(), b"opaque payload");
        assert_eq!(
            catalog.to_bytes(Default::default())?.as_slice(),
            source.as_ref()
        );
        let mut streamed = Vec::new();
        catalog.write_to(&mut streamed, Default::default())?;
        assert_eq!(streamed.as_slice(), source.as_ref());
        Ok(())
    }

    #[test]
    fn snapshots_a_positional_source_in_bounded_reads() -> Result<()> {
        let bytes = zip(&[("Metadata/a", b"a"), ("Data/b", b"b")])?;
        let source = TestSource::new(bytes.clone(), 3, false);
        let catalog = Catalog::from_read_at(&source, Default::default())?;

        assert!(source.reads.load(Ordering::Relaxed) > 1);
        assert_eq!(catalog.to_bytes(Default::default())?, bytes);
        assert_eq!(
            catalog.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Metadata/a", "Data/b"]
        );
        Ok(())
    }

    #[test]
    fn checks_positional_source_limits_before_reading() -> Result<()> {
        let bytes = zip(&[("Data/a", b"a")])?;
        let source = TestSource::new(bytes, 4, false);
        let limits = Limits::new(1, 10, 100, 100, 100)?;

        assert!(matches!(
            Catalog::from_read_at(&source, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::InputBytes,
                ..
            })
        ));
        assert_eq!(source.reads.load(Ordering::Relaxed), 0);
        Ok(())
    }

    #[test]
    fn rejects_a_positional_source_that_changes_during_snapshot() -> Result<()> {
        let bytes = zip(&[("Data/a", b"a")])?;
        let source = TestSource::new(bytes, 4, true);
        let error = Catalog::from_read_at(&source, Default::default())
            .err()
            .ok_or_else(|| {
                Error::InvalidBundle("changed source unexpectedly parsed successfully".to_owned())
            })?;

        assert!(matches!(
            error,
            Error::SourceChanged { expected, observed }
                if expected.id() == 41
                    && expected.revision() == 0
                    && observed.id() == 41
                    && observed.revision() == 1
        ));
        Ok(())
    }

    #[test]
    fn retains_unsupported_compression_as_opaque_raw_record() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(99);
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let entry = catalog.iter().next().ok_or_else(|| {
            Error::InvalidBundle("opaque metadata test produced no entry".to_owned())
        })?;

        assert!(entry.is_opaque());
        assert_eq!(entry.metadata().central().compression_method(), 99);
        assert_eq!(entry.data(), b"opaque payload");
        assert!(matches!(
            entry.payload(),
            EntryPayload::Opaque(record) if record.compressed_data() == b"opaque payload"
        ));
        assert_eq!(catalog.to_bytes(Default::default())?, bytes);
        Ok(())
    }

    #[test]
    fn rejects_truncated_local_metadata_before_materializing_payload() {
        let (mut bytes, _central_offset, _central_end) = physical_zip(0);
        bytes[28..30].copy_from_slice(&u16::MAX.to_le_bytes());
        assert!(matches!(
            Catalog::from_bytes(&bytes, Default::default()),
            Err(Error::InvalidBundle(message)) if message.contains("local file header")
        ));
    }

    #[test]
    fn rejects_output_limits_before_writing_any_bytes() -> Result<()> {
        let entries: [(&str, &[u8]); 2] = [("Data/a", b"a"), ("Data/b", b"b")];
        let limits = Limits::new(1024, 1, 1024, 1024, 1024)?;
        let mut sink = Vec::new();
        let result = write_to(entries.iter().copied(), &mut sink, limits);
        let error = result
            .err()
            .ok_or_else(|| Error::InvalidBundle("output unexpectedly succeeded".to_owned()))?;
        assert!(matches!(
            error,
            Error::Limit {
                kind: crate::LimitKind::Entries,
                ..
            }
        ));
        assert!(sink.is_empty());
        Ok(())
    }

    #[test]
    fn flattens_legacy_index_before_outer_entries() -> Result<()> {
        let index = zip(&[("Index/Document.iwa", b"iwa")])?;
        let bytes = zip(&[
            ("legacy.pages/Index.zip", &index),
            ("legacy.pages/Data/a", b"a"),
        ])?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        assert_eq!(
            catalog.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Index/Document.iwa", "Data/a"]
        );
        Ok(())
    }

    #[test]
    fn preserves_nested_index_limit_error_type() -> Result<()> {
        let index = zip(&[
            ("Index/Document.iwa", b"iwa"),
            ("Index/CalculationEngine.iwa", b"iwa"),
        ])?;
        let bytes = zip(&[("legacy.pages/Index.zip", &index)])?;
        let input = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("test legacy package length does not fit u64".to_owned())
        })?;
        let limits = Limits::new(input, 1, input, input, 1024)?;

        assert!(matches!(
            Catalog::from_bytes(&bytes, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::Entries,
                observed: 2,
                maximum: 1,
            })
        ));
        Ok(())
    }

    #[test]
    fn rejects_declared_nested_index_size_before_decompression() -> Result<()> {
        let repeated = vec![0u8; 64 * 1024];
        let index = zip(&[("Index/Document.iwa", repeated.as_slice())])?;
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        writer.write_deflated("legacy.pages/Index.zip", &index)?;
        let bytes = writer.finish_to_bytes()?;
        assert!(bytes.len() < index.len());
        let input = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("test legacy package length does not fit u64".to_owned())
        })?;
        let nested = u64::try_from(index.len()).map_err(|_error| {
            Error::InvalidBundle("test nested index length does not fit u64".to_owned())
        })?;
        let limits = Limits::new(input, 10, nested, nested, 1024)?;

        assert!(matches!(
            Catalog::from_bytes(&bytes, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::InputBytes,
                observed,
                maximum,
            }) if observed == nested && maximum == input
        ));
        Ok(())
    }

    #[test]
    fn rejects_legacy_non_iwa_members() -> Result<()> {
        let index = zip(&[("Index/Document.iwa", b"iwa"), ("Metadata/a", b"bad")])?;
        let bytes = zip(&[("legacy.pages/Index.zip", &index)])?;
        assert!(matches!(
            Catalog::from_bytes(&bytes, Default::default()),
            Err(Error::InvalidBundle(message)) if message.contains("non-IWA")
        ));
        Ok(())
    }

    #[test]
    fn rejects_mixed_direct_and_legacy_representations() -> Result<()> {
        let index = zip(&[("Index/Document.iwa", b"iwa")])?;
        let bytes = zip(&[
            ("legacy.pages/Index.zip", &index),
            ("Index/CalculationEngine.iwa", b"iwa"),
        ])?;
        assert!(matches!(
            Catalog::from_bytes(&bytes, Default::default()),
            Err(Error::InvalidBundle(message)) if message.contains("mixes direct IWA")
        ));
        Ok(())
    }

    #[test]
    fn reassembles_stored_edit_while_preserving_physical_provenance() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let before = catalog.iter().collect::<Vec<_>>();
        let edited = catalog.reassemble_to_bytes(
            &[EntryEdit::new(
                "Opaque/entry.bin",
                b"new payload with a different size",
            )],
            Limits::default(),
        )?;
        let after_catalog = Catalog::from_bytes(&edited, Default::default())?;
        let after = after_catalog.iter().collect::<Vec<_>>();

        assert_eq!(
            after.iter().map(|entry| entry.name()).collect::<Vec<_>>(),
            ["Untouched/a", "Opaque/entry.bin"]
        );
        assert_eq!(after[0].data(), before[0].data());
        assert_eq!(
            after[0].raw_record().local_record(),
            before[0].raw_record().local_record()
        );
        assert_eq!(
            after[0].raw_record().central_directory_record(),
            before[0].raw_record().central_directory_record()
        );
        assert_eq!(after[1].data(), b"new payload with a different size");
        assert_eq!(after[1].raw_name(), before[1].raw_name());
        assert_eq!(after[1].metadata().local(), before[1].metadata().local());
        assert_eq!(
            after[1].metadata().central().name(),
            before[1].metadata().central().name()
        );
        assert_eq!(
            after[1].metadata().central().extra(),
            before[1].metadata().central().extra()
        );
        assert_eq!(
            after[1].metadata().central().comment(),
            before[1].metadata().central().comment()
        );
        let archive = soapberry_zip::ZipArchive::from_slice(&edited)?;
        assert_eq!(archive.comment().as_bytes(), b"archive-comment\0\xfe");
        Ok(())
    }

    #[test]
    fn reassembles_deflate_edit_and_round_trips_metadata() -> Result<()> {
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        writer.write_deflated("Compressed/data", b"old deflate payload")?;
        writer.write_stored("Untouched/data", b"keep")?;
        let bytes = writer.finish_to_bytes()?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let before = catalog
            .iter()
            .next()
            .ok_or_else(|| Error::InvalidBundle("deflate fixture has no first entry".to_owned()))?;
        assert_eq!(before.metadata().central().compression_method(), 8);

        let edited = catalog.reassemble_to_bytes(
            &[EntryEdit::new(
                "Compressed/data",
                b"replacement deflate payload with more bytes",
            )],
            Limits::default(),
        )?;
        let after_catalog = Catalog::from_bytes(&edited, Default::default())?;
        let after = after_catalog.iter().next().ok_or_else(|| {
            Error::InvalidBundle("reassembled deflate fixture has no first entry".to_owned())
        })?;

        assert_eq!(after.data(), b"replacement deflate payload with more bytes");
        assert_eq!(after.metadata().central().compression_method(), 8);
        assert_eq!(after.metadata().local(), before.metadata().local());
        assert_eq!(
            after.metadata().central().name(),
            before.metadata().central().name()
        );
        assert_eq!(
            after.metadata().central().extra(),
            before.metadata().central().extra()
        );
        assert_eq!(
            after.metadata().central().comment(),
            before.metadata().central().comment()
        );
        assert_eq!(
            after.metadata().crc32(),
            soapberry_zip::crc32(b"replacement deflate payload with more bytes")
        );
        Ok(())
    }

    #[test]
    fn deflate_patch_preserves_untouched_count_and_central_record()
    -> std::result::Result<(), Box<dyn std::error::Error>> {
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        writer.write_deflated("Compressed/data", b"old deflate payload")?;
        writer.write_stored("Untouched/data", b"untouched payload")?;
        let source = writer.finish_to_bytes()?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let source_untouched = catalog
            .iter()
            .find(|entry| entry.name() == "Untouched/data")
            .ok_or_else(|| {
                Error::InvalidBundle("deflate patch fixture lost untouched entry".to_owned())
            })?;

        let patch = catalog.reassemble_to_patch(
            &[EntryEdit::new(
                "Compressed/data",
                b"replacement deflate payload with more bytes",
            )],
            Limits::default(),
        )?;
        let target = patch.apply(&source)?;
        let target_catalog = Catalog::from_bytes(&target, Default::default())?;
        let target_untouched = target_catalog
            .iter()
            .find(|entry| entry.name() == "Untouched/data")
            .ok_or_else(|| {
                Error::InvalidBundle("reassembled deflate patch lost untouched entry".to_owned())
            })?;

        assert_eq!(target_catalog.len(), catalog.len());
        assert_eq!(target_catalog.len(), 2);
        assert_eq!(raw_u16(&source[source.len() - 22..], 10), Some(2));
        assert_eq!(raw_u16(&target[target.len() - 22..], 10), Some(2));
        assert_eq!(target_untouched.data(), source_untouched.data());
        assert_eq!(
            target_untouched.raw_record().compressed_data(),
            source_untouched.raw_record().compressed_data()
        );
        assert_eq!(
            target_untouched.raw_record().local_record(),
            source_untouched.raw_record().local_record()
        );
        let source_central = source_untouched.raw_record().central_directory_record();
        let target_central = target_untouched.raw_record().central_directory_record();
        assert_eq!(&target_central[..42], &source_central[..42]);
        assert_eq!(&target_central[46..], &source_central[46..]);
        assert_ne!(&target_central[42..46], &source_central[42..46]);
        assert_eq!(
            target_untouched.metadata().local(),
            source_untouched.metadata().local()
        );
        assert_eq!(
            target_untouched.metadata().central(),
            source_untouched.metadata().central()
        );
        assert_eq!(patch.inverse().apply(&target)?, source);
        Ok(())
    }

    #[test]
    fn deletes_a_member_and_preserves_the_remaining_physical_record() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let before = catalog.iter().collect::<Vec<_>>();
        let rebuilt =
            catalog.reassemble_with_deletions_to_bytes(&[], &["Untouched/a"], Limits::default())?;
        let after_catalog = Catalog::from_bytes(&rebuilt, Default::default())?;
        let after = after_catalog.iter().collect::<Vec<_>>();

        assert_eq!(after.len(), 1);
        assert_eq!(after[0].name(), "Opaque/entry.bin");
        assert_eq!(after[0].data(), before[1].data());
        assert_eq!(
            after[0].raw_record().compressed_data(),
            before[1].raw_record().compressed_data()
        );
        assert_eq!(
            after[0].raw_record().local_record(),
            before[1].raw_record().local_record()
        );
        assert_eq!(after[0].raw_name(), before[1].raw_name());
        assert_eq!(after[0].metadata().local(), before[1].metadata().local());
        assert_eq!(
            after[0].metadata().central(),
            before[1].metadata().central()
        );

        let old_central = before[1].raw_record().central_directory_record();
        let new_central = after[0].raw_record().central_directory_record();
        assert_eq!(&new_central[..42], &old_central[..42]);
        assert_eq!(&new_central[46..], &old_central[46..]);
        assert_ne!(&new_central[42..46], &old_central[42..46]);

        let archive = soapberry_zip::ZipArchive::from_slice(&rebuilt)?;
        assert_eq!(archive.comment().as_bytes(), b"archive-comment\0\xfe");
        let eocd = rebuilt.len() - (22 + b"archive-comment\0\xfe".len());
        assert_eq!(raw_u16(&rebuilt[eocd..], 8), Some(1));
        assert_eq!(raw_u16(&rebuilt[eocd..], 10), Some(1));

        let ordered = zip(&[
            ("Data/first", b"1"),
            ("Data/middle", b"2"),
            ("Data/last", b"3"),
        ])?;
        let ordered_catalog = Catalog::from_bytes(&ordered, Default::default())?;
        let ordered_rebuilt = ordered_catalog.reassemble_with_deletions_to_bytes(
            &[],
            &["Data/middle"],
            Limits::default(),
        )?;
        let retained = Catalog::from_bytes(&ordered_rebuilt, Default::default())?;
        assert_eq!(
            retained.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Data/first", "Data/last"]
        );
        assert_eq!(
            retained.iter().map(Entry::data).collect::<Vec<_>>(),
            [&b"1"[..], &b"3"[..]]
        );
        Ok(())
    }

    #[test]
    fn combines_an_edit_and_deletion_in_one_reassembly() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let before = catalog.iter().collect::<Vec<_>>();
        let rebuilt = catalog.reassemble_with_deletions_to_bytes(
            &[EntryEdit::new(
                "Opaque/entry.bin",
                b"edited after the preceding member was deleted",
            )],
            &["Untouched/a"],
            Limits::default(),
        )?;
        let after_catalog = Catalog::from_bytes(&rebuilt, Default::default())?;
        let after = after_catalog.iter().collect::<Vec<_>>();

        assert_eq!(after.len(), 1);
        assert_eq!(after[0].name(), "Opaque/entry.bin");
        assert_eq!(
            after[0].data(),
            b"edited after the preceding member was deleted"
        );
        assert_eq!(after[0].raw_name(), before[1].raw_name());
        assert_eq!(after[0].metadata().local(), before[1].metadata().local());
        assert_eq!(
            after[0].metadata().central().extra(),
            before[1].metadata().central().extra()
        );
        assert_eq!(
            after[0].metadata().central().comment(),
            before[1].metadata().central().comment()
        );
        Ok(())
    }

    #[test]
    fn deletion_can_remove_an_opaque_member_without_decoding_it() -> Result<()> {
        let (bytes, _central_offset, _central_end) = physical_zip(99);
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        assert!(catalog.iter().next().is_some_and(Entry::is_opaque));

        let rebuilt = catalog.reassemble_with_deletions_to_bytes(
            &[],
            &["Opaque/entry.bin"],
            Limits::default(),
        )?;
        let after = Catalog::from_bytes(&rebuilt, Default::default())?;
        assert!(after.is_empty());
        let eocd = rebuilt.len() - (22 + b"archive-comment\0\xfe".len());
        assert_eq!(raw_u16(&rebuilt[eocd..], 8), Some(0));
        assert_eq!(raw_u16(&rebuilt[eocd..], 10), Some(0));
        assert_eq!(raw_u32(&rebuilt[eocd..], 12), Some(0));
        Ok(())
    }

    #[test]
    fn deletion_selection_is_exact_unique_and_disjoint_from_edits() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;

        let deletion_cases: [&[&str]; 3] = [
            &["Missing/entry"],
            &["Untouched"],
            &["Untouched/a", "Untouched/a"],
        ];
        for deleted_names in deletion_cases {
            assert!(matches!(
                catalog.reassemble_with_deletions_to_bytes(&[], deleted_names, Limits::default()),
                Err(Error::Reassembly(_))
            ));
        }
        assert!(matches!(
            catalog.reassemble_with_deletions_to_bytes(
                &[EntryEdit::new("Untouched/a", b"edit")],
                &["Untouched/a"],
                Limits::default()
            ),
            Err(Error::Reassembly(message)) if message.contains("both edited and deleted")
        ));
        Ok(())
    }

    #[test]
    fn deletion_reassembly_enforces_shape_and_output_limits() -> Result<()> {
        let index = zip(&[("Index/Document.iwa", b"iwa")])?;
        let legacy = zip(&[
            ("legacy.pages/Index.zip", index.as_slice()),
            ("legacy.pages/Data/a", b"a"),
        ])?;
        let legacy_catalog = Catalog::from_bytes(&legacy, Default::default())?;
        assert_eq!(
            legacy_catalog.reassemble_with_deletions_to_bytes(&[], &[], Limits::default())?,
            legacy
        );
        assert!(matches!(
            legacy_catalog.reassemble_with_deletions_to_bytes(
                &[],
                &["Data/a"],
                Limits::default()
            ),
            Err(Error::Reassembly(message)) if message.contains("legacy nested Index.zip")
        ));

        let bytes = physical_two_entry_zip();
        let eocd = bytes
            .windows(4)
            .rposition(|window| window == 0x0605_4b50u32.to_le_bytes())
            .ok_or_else(|| Error::InvalidBundle("test ZIP has no EOCD".to_owned()))?;
        let tail = &bytes[eocd..];
        let central_size = raw_u32(tail, 12).ok_or_else(|| {
            Error::InvalidBundle("test ZIP has no central directory size".to_owned())
        })?;
        let central_offset = raw_u32(tail, 16).ok_or_else(|| {
            Error::InvalidBundle("test ZIP has no central directory offset".to_owned())
        })?;
        let mut with_zip64_locator = Vec::new();
        with_zip64_locator.extend_from_slice(&bytes[..eocd]);
        push_u32(&mut with_zip64_locator, 0x0606_4b50);
        with_zip64_locator.extend_from_slice(&44u64.to_le_bytes());
        push_u16(&mut with_zip64_locator, 45);
        push_u16(&mut with_zip64_locator, 45);
        push_u32(&mut with_zip64_locator, 0);
        push_u32(&mut with_zip64_locator, 0);
        with_zip64_locator.extend_from_slice(&2u64.to_le_bytes());
        with_zip64_locator.extend_from_slice(&2u64.to_le_bytes());
        with_zip64_locator.extend_from_slice(&u64::from(central_size).to_le_bytes());
        with_zip64_locator.extend_from_slice(&u64::from(central_offset).to_le_bytes());
        push_u32(&mut with_zip64_locator, 0x0706_4b50);
        push_u32(&mut with_zip64_locator, 0);
        with_zip64_locator.extend_from_slice(
            &u64::try_from(eocd)
                .map_err(|_error| {
                    Error::InvalidBundle("test ZIP64 offset does not fit u64".to_owned())
                })?
                .to_le_bytes(),
        );
        push_u32(&mut with_zip64_locator, 1);
        let standard_eocd = with_zip64_locator.len();
        with_zip64_locator.extend_from_slice(tail);
        with_zip64_locator[standard_eocd + 8..standard_eocd + 12].copy_from_slice(&[0xff; 4]);
        let zip64_catalog = Catalog::from_bytes(&with_zip64_locator, Default::default())?;
        assert!(matches!(
            zip64_catalog.reassemble_with_deletions_to_bytes(
                &[],
                &["Untouched/a"],
                Limits::default()
            ),
            Err(Error::Reassembly(_))
        ));

        let source_size = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("test ZIP length does not fit u64".to_owned())
        })?;
        let limits = Limits::new(source_size, 10, 4096, 4096, 1024)?;
        assert!(matches!(
            Catalog::from_bytes(&bytes, Default::default())?.reassemble_with_deletions_to_bytes(
                &[EntryEdit::new("Opaque/entry.bin", &[b'x'; 1024])],
                &["Untouched/a"],
                limits
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::OutputBytes,
                ..
            })
        ));
        Ok(())
    }

    #[test]
    fn empty_reassembly_uses_the_exact_noop_source_path() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        assert_eq!(catalog.reassemble_to_bytes(&[], Limits::default())?, bytes);
        assert_eq!(
            catalog.reassemble_with_deletions_to_bytes(&[], &[], Limits::default())?,
            bytes
        );
        let mut streamed = Vec::new();
        catalog.write_reassembled_to(&[], &mut streamed, Limits::default())?;
        assert_eq!(streamed, bytes);

        let source_size = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("test ZIP length does not fit u64".to_owned())
        })?;
        let limits = Limits::new(source_size - 1, 10, 4096, 4096, 1024)?;
        let mut limited_sink = vec![0xde, 0xad, 0xbe, 0xef];
        assert!(matches!(
            catalog.write_reassembled_to(&[], &mut limited_sink, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::InputBytes,
                ..
            })
        ));
        assert_eq!(limited_sink, [0xde, 0xad, 0xbe, 0xef]);
        Ok(())
    }

    #[test]
    fn prepared_reassembly_reports_exact_final_workspace_and_executes() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let edits = [EntryEdit::new("Untouched/a", b"replacement payload")];
        let prepared = catalog.prepare_reassembly(&edits, Limits::default())?;
        let requirements = prepared.execution_requirements();

        assert_eq!(requirements.output_bytes(), prepared.output_bytes());
        assert_eq!(requirements.offset_count(), 2);
        assert_eq!(
            requirements.scratch_bytes(),
            requirements.offset_count() * size_of::<Option<u64>>()
        );
        assert_eq!(requirements.retained_bytes(), requirements.output_bytes());
        assert_eq!(requirements.allocations(), 2);

        let output = prepared.execute(requirements.exact_limits())?;
        assert_eq!(
            output,
            catalog.reassemble_to_bytes(&edits, Limits::default())?
        );
        Ok(())
    }

    #[test]
    fn prepared_reassembly_rejects_allocation_ceiling_before_execution() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let edits = [EntryEdit::new("Untouched/a", b"replacement payload")];
        let prepared = catalog.prepare_reassembly(&edits, Limits::default())?;
        let requirements = prepared.execution_requirements();

        let mut limits = requirements.exact_limits();
        limits.max_output_bytes = requirements.output_bytes() - 1;
        assert!(matches!(
            prepared.execute(limits),
            Err(Error::Limit {
                kind: crate::LimitKind::OutputBytes,
                ..
            })
        ));

        let prepared = catalog.prepare_reassembly(&edits, Limits::default())?;
        let requirements = prepared.execution_requirements();
        let mut limits = requirements.exact_limits();
        limits.max_offset_count = requirements.offset_count() - 1;
        assert!(matches!(
            prepared.execute(limits),
            Err(Error::Allocation {
                resource: "reassembled ZIP local offsets",
                ..
            })
        ));
        Ok(())
    }

    #[test]
    fn prepared_noop_reassembly_retains_exact_source_and_needs_no_offsets() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let prepared = catalog.prepare_reassembly(&[], Limits::default())?;
        let requirements = prepared.execution_requirements();
        assert_eq!(requirements.output_bytes(), bytes.len());
        assert_eq!(requirements.offset_count(), 0);
        assert_eq!(requirements.scratch_bytes(), 0);
        assert_eq!(requirements.allocations(), 1);
        assert_eq!(prepared.execute(requirements.exact_limits())?, bytes);
        Ok(())
    }

    #[test]
    fn exact_noop_reassembly_enforces_the_total_uncompressed_limit() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let input = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("test ZIP length does not fit u64".to_owned())
        })?;
        let limits = Limits::new(input, 10, 4096, 1, 1024)?;

        for edits in [
            Vec::new(),
            vec![EntryEdit::new("Untouched/a", b"keep this payload")],
        ] {
            assert!(matches!(
                catalog.reassemble_to_bytes(&edits, limits),
                Err(Error::Limit {
                    kind: crate::LimitKind::TotalBytes,
                    ..
                })
            ));
        }
        let mut sink = vec![0xde, 0xad];
        assert!(matches!(
            catalog.write_reassembled_to(&[], &mut sink, limits),
            Err(Error::Limit {
                kind: crate::LimitKind::TotalBytes,
                ..
            })
        ));
        assert_eq!(sink, [0xde, 0xad]);
        Ok(())
    }

    #[test]
    fn identical_nonempty_edits_use_the_exact_source_for_store_and_deflate() -> Result<()> {
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        writer.write_stored("Stored/data", b"stored payload")?;
        writer.write_deflated("Deflated/data", b"deflated payload repeated")?;
        let bytes = writer.finish_to_bytes()?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let edits = catalog
            .iter()
            .map(|entry| EntryEdit::new(entry.name(), entry.data()))
            .collect::<Vec<_>>();

        assert_eq!(
            catalog.reassemble_to_bytes(&edits, Limits::default())?,
            bytes
        );
        Ok(())
    }

    #[test]
    fn identical_nonempty_edits_preserve_legacy_source() -> Result<()> {
        let index = zip(&[("Index/Document.iwa", b"iwa")])?;
        let bytes = zip(&[
            ("legacy.pages/Index.zip", index.as_slice()),
            ("legacy.pages/Data/a", b"a"),
        ])?;
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let edits = catalog
            .iter()
            .map(|entry| EntryEdit::new(entry.name(), entry.data()))
            .collect::<Vec<_>>();

        assert_eq!(
            catalog.reassemble_to_bytes(&edits, Limits::default())?,
            bytes
        );
        Ok(())
    }

    #[test]
    fn rejected_edits_leave_the_sink_untouched() -> Result<()> {
        let bytes = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&bytes, Default::default())?;
        let original_sink = vec![0xde, 0xad, 0xbe, 0xef];

        let cases = [
            vec![
                EntryEdit::new("Opaque/entry.bin", b"one"),
                EntryEdit::new("Opaque/entry.bin", b"two"),
            ],
            vec![EntryEdit::new("Missing/entry", b"missing")],
        ];
        for edits in cases {
            let mut sink = original_sink.clone();
            assert!(matches!(
                catalog.write_reassembled_to(&edits, &mut sink, Limits::default()),
                Err(Error::Reassembly(_))
            ));
            assert_eq!(sink, original_sink);
        }

        let (opaque_bytes, _central_offset, _central_end) = physical_zip(99);
        let opaque_catalog = Catalog::from_bytes(&opaque_bytes, Default::default())?;
        let mut opaque_sink = original_sink.clone();
        assert!(matches!(
            opaque_catalog.write_reassembled_to(
                &[EntryEdit::new("Opaque/entry.bin", b"cannot edit")],
                &mut opaque_sink,
                Limits::default()
            ),
            Err(Error::Reassembly(_))
        ));
        assert_eq!(opaque_sink, original_sink);

        let input_limit = u64::try_from(bytes.len()).map_err(|_error| {
            Error::InvalidBundle("test ZIP length does not fit u64".to_owned())
        })?;
        let limits = Limits::new(input_limit, 10, 4096, 4096, 1024)?;
        let mut limited_sink = original_sink.clone();
        assert!(matches!(
            catalog.write_reassembled_to(
                &[EntryEdit::new("Opaque/entry.bin", &[b'x'; 1024])],
                &mut limited_sink,
                limits
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::OutputBytes,
                ..
            })
        ));
        assert_eq!(limited_sink, original_sink);
        Ok(())
    }

    #[test]
    fn inserts_at_append_front_middle_and_equal_positions_deterministically() -> Result<()> {
        let source = zip(&[("Data/a", b"a"), ("Data/b", b"b"), ("Data/c", b"c")])?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;

        let append = catalog.reassemble_with_insertions_to_bytes(
            &[EntryInsertion::new("Data/append", b"append")],
            Limits::default(),
        )?;
        assert_eq!(
            Catalog::from_bytes(&append, Default::default())?
                .iter()
                .map(Entry::name)
                .collect::<Vec<_>>(),
            ["Data/a", "Data/b", "Data/c", "Data/append"]
        );

        let front = catalog.reassemble_with_insertions_to_bytes(
            &[EntryInsertion::at(0, "Data/front", b"front")],
            Limits::default(),
        )?;
        assert_eq!(
            Catalog::from_bytes(&front, Default::default())?
                .iter()
                .map(Entry::name)
                .collect::<Vec<_>>(),
            ["Data/front", "Data/a", "Data/b", "Data/c"]
        );

        let middle = catalog.reassemble_with_insertions_to_bytes(
            &[EntryInsertion::at(1, "Data/middle", b"middle")],
            Limits::default(),
        )?;
        assert_eq!(
            Catalog::from_bytes(&middle, Default::default())?
                .iter()
                .map(Entry::name)
                .collect::<Vec<_>>(),
            ["Data/a", "Data/middle", "Data/b", "Data/c"]
        );

        let equal = catalog.reassemble_with_insertions_to_bytes(
            &[
                EntryInsertion::at(1, "Data/first", b"first"),
                EntryInsertion::at(1, "Data/second", b"second"),
                EntryInsertion::at(1, "Data/third", b"third"),
            ],
            Limits::default(),
        )?;
        assert_eq!(
            Catalog::from_bytes(&equal, Default::default())?
                .iter()
                .map(Entry::name)
                .collect::<Vec<_>>(),
            [
                "Data/a",
                "Data/first",
                "Data/second",
                "Data/third",
                "Data/b",
                "Data/c",
            ]
        );
        Ok(())
    }

    #[test]
    fn insertion_preserves_untouched_raw_records_and_metadata() -> Result<()> {
        let source = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let before = catalog.iter().collect::<Vec<_>>();
        let rebuilt = catalog.reassemble_with_insertions_to_bytes(
            &[EntryInsertion::at(0, "Data/new", b"new payload")],
            Limits::default(),
        )?;
        let after_catalog = Catalog::from_bytes(&rebuilt, Default::default())?;
        let after = after_catalog.iter().collect::<Vec<_>>();

        assert_eq!(
            after.iter().map(|entry| entry.name()).collect::<Vec<_>>(),
            ["Data/new", "Untouched/a", "Opaque/entry.bin"]
        );
        assert_eq!(after[0].data(), b"new payload");
        for (before, after) in before.iter().zip(after[1..].iter()) {
            assert_eq!(after.data(), before.data());
            assert_eq!(after.raw_name(), before.raw_name());
            assert_eq!(after.metadata().local(), before.metadata().local());
            assert_eq!(
                after.metadata().central().name(),
                before.metadata().central().name()
            );
            assert_eq!(
                after.metadata().central().extra(),
                before.metadata().central().extra()
            );
            assert_eq!(
                after.metadata().central().comment(),
                before.metadata().central().comment()
            );
            assert_eq!(
                after.raw_record().local_record(),
                before.raw_record().local_record()
            );

            let old_central = before.raw_record().central_directory_record();
            let new_central = after.raw_record().central_directory_record();
            assert_eq!(&new_central[..42], &old_central[..42]);
            assert_eq!(&new_central[46..], &old_central[46..]);
        }
        Ok(())
    }

    #[test]
    fn insertion_combines_with_edit_and_delete_in_one_transaction() -> Result<()> {
        let source = physical_two_entry_zip();
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let rebuilt = catalog.reassemble_with_changes_to_bytes(
            &[EntryInsertion::at(0, "Data/new", b"new")],
            &[EntryEdit::new("Opaque/entry.bin", b"edited")],
            &["Untouched/a"],
            Limits::default(),
        )?;
        let after = Catalog::from_bytes(&rebuilt, Default::default())?;
        assert_eq!(
            after.iter().map(Entry::name).collect::<Vec<_>>(),
            ["Data/new", "Opaque/entry.bin"]
        );
        assert_eq!(after.iter().next().map(Entry::data), Some(&b"new"[..]));
        assert_eq!(after.iter().nth(1).map(Entry::data), Some(&b"edited"[..]));
        Ok(())
    }

    #[test]
    fn insertion_supports_a_deflated_source_and_keeps_existing_compression() -> Result<()> {
        let mut writer =
            StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
        writer.write_deflated("Compressed/data", b"old deflate payload")?;
        writer.write_stored("Untouched/data", b"old stored payload")?;
        let source = writer.finish_to_bytes()?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let rebuilt = catalog.reassemble_with_insertions_to_bytes(
            &[EntryInsertion::new("Data/new", b"new")],
            Limits::default(),
        )?;
        let after = Catalog::from_bytes(&rebuilt, Default::default())?;
        let entries = after.iter().collect::<Vec<_>>();
        assert_eq!(
            entries.iter().map(|entry| entry.name()).collect::<Vec<_>>(),
            ["Compressed/data", "Untouched/data", "Data/new"]
        );
        assert_eq!(entries[0].metadata().central().compression_method(), 8);
        assert_eq!(entries[1].metadata().central().compression_method(), 0);
        assert_eq!(entries[2].metadata().central().compression_method(), 0);
        assert_eq!(entries[0].data(), b"old deflate payload");
        assert_eq!(entries[1].data(), b"old stored payload");
        assert_eq!(entries[2].data(), b"new");
        Ok(())
    }

    #[test]
    fn insertion_rejects_collisions_unsafe_names_and_invalid_positions() -> Result<()> {
        let source = zip(&[("Data/a", b"a"), ("Data/b", b"b")])?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;

        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::new("Data/a", b"duplicate")],
                Limits::default()
            ),
            Err(Error::Reassembly(message)) if message.contains("duplicates")
        ));
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[
                    EntryInsertion::new("Data/new", b"one"),
                    EntryInsertion::new("Data/new", b"two"),
                ],
                Limits::default()
            ),
            Err(Error::Reassembly(message)) if message.contains("requested more than once")
        ));
        for name in [
            "",
            "/absolute",
            "../escape",
            "Data//empty",
            "Data/./dot",
            "Data\\slash",
        ] {
            assert!(matches!(
                catalog.reassemble_with_insertions_to_bytes(
                    &[EntryInsertion::new(name, b"payload")],
                    Limits::default()
                ),
                Err(Error::Reassembly(message)) if message.contains("portable ZIP path")
            ));
        }
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::at(3, "Data/new", b"payload")],
                Limits::default()
            ),
            Err(Error::Reassembly(message)) if message.contains("exceeds")
        ));
        Ok(())
    }

    #[test]
    fn insertion_preflights_entry_name_data_total_and_output_limits() -> Result<()> {
        let source = zip(&[("Data/a", b"a"), ("Data/b", b"b")])?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let source_size = u64::try_from(source.len()).map_err(|_error| {
            Error::InvalidBundle("test ZIP length does not fit u64".to_owned())
        })?;

        let entry_limit = Limits::new(source_size + 1_000, 10, 1, 4_096, 1_024)?;
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::new("Data/new", b"too long")],
                entry_limit
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                ..
            })
        ));

        let name_limit = Limits::new(source_size, 10, 4_096, 4_096, 1_024)?;
        let long_name = format!("Data/{}", "x".repeat(source.len()));
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::new(&long_name, b"payload")],
                name_limit
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::MemberNameBytes,
                ..
            })
        ));

        let count_limit = Limits::new(source_size + 1_000, 2, 4_096, 4_096, 1_024)?;
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::new("Data/new", b"payload")],
                count_limit
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::Entries,
                ..
            })
        ));

        let total_limit = Limits::new(source_size + 1_000, 10, 4_096, 1, 1_024)?;
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::new("Data/new", b"payload")],
                total_limit
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::TotalBytes,
                ..
            })
        ));

        let output_limit = Limits::new(source_size, 10, 4_096, 4_096, 1_024)?;
        assert!(matches!(
            catalog.reassemble_with_insertions_to_bytes(
                &[EntryInsertion::new("Data/new", b"payload")],
                output_limit
            ),
            Err(Error::Limit {
                kind: crate::LimitKind::OutputBytes,
                ..
            })
        ));
        Ok(())
    }

    #[test]
    fn prepared_insertions_report_and_enforce_allocation_requirements() -> Result<()> {
        let source = zip(&[("Data/a", b"a"), ("Data/b", b"b")])?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let insertions = [EntryInsertion::at(1, "Data/new", b"payload")];
        let prepared =
            catalog.prepare_reassembly_with_insertions(&insertions, Limits::default())?;
        let requirements = prepared.execution_requirements();
        assert_eq!(requirements.offset_count(), 3);
        assert_eq!(requirements.scratch_bytes(), 3 * size_of::<Option<u64>>());
        assert_eq!(requirements.allocations(), 2);
        let output = prepared.execute(requirements.exact_limits())?;
        assert_eq!(Catalog::from_bytes(&output, Default::default())?.len(), 3);

        let prepared =
            catalog.prepare_reassembly_with_insertions(&insertions, Limits::default())?;
        let requirements = prepared.execution_requirements();
        let mut limits = requirements.exact_limits();
        limits.max_output_bytes = requirements.output_bytes() - 1;
        assert!(matches!(
            prepared.execute(limits),
            Err(Error::Limit {
                kind: crate::LimitKind::OutputBytes,
                ..
            })
        ));

        let prepared =
            catalog.prepare_reassembly_with_insertions(&insertions, Limits::default())?;
        let requirements = prepared.execution_requirements();
        let mut limits = requirements.exact_limits();
        limits.max_offset_count = requirements.offset_count() - 1;
        assert!(matches!(
            prepared.execute(limits),
            Err(Error::Allocation {
                resource: "reassembled ZIP local offsets",
                ..
            })
        ));

        let prepared =
            catalog.prepare_reassembly_with_insertions(&insertions, Limits::default())?;
        let requirements = prepared.execution_requirements();
        let mut limits = requirements.exact_limits();
        limits.max_scratch_bytes = requirements.scratch_bytes() - 1;
        assert!(matches!(
            prepared.execute(limits),
            Err(Error::Allocation {
                resource: "reassembled ZIP scratch bytes",
                ..
            })
        ));

        let prepared =
            catalog.prepare_reassembly_with_insertions(&insertions, Limits::default())?;
        let mut limits = prepared.execution_requirements().exact_limits();
        limits.max_allocations = 1;
        assert!(matches!(
            prepared.execute(limits),
            Err(Error::Allocation {
                resource: "reassembled ZIP allocation events",
                ..
            })
        ));
        Ok(())
    }

    #[test]
    fn insertion_failures_leave_sink_and_source_untouched_and_empty_is_exact_noop() -> Result<()> {
        let source = zip(&[("Data/a", b"a"), ("Data/b", b"b")])?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let original_sink = vec![0xde, 0xad, 0xbe, 0xef];
        let mut sink = original_sink.clone();
        assert!(matches!(
            catalog.write_reassembled_with_changes_to(
                &[EntryInsertion::new("../bad", b"payload")],
                &[],
                &[],
                &mut sink,
                Limits::default()
            ),
            Err(Error::Reassembly(_))
        ));
        assert_eq!(sink, original_sink);
        assert_eq!(catalog.to_bytes(Default::default())?, source);

        assert_eq!(
            catalog.reassemble_with_insertions_to_bytes(&[], Limits::default())?,
            source
        );
        let prepared = catalog.prepare_reassembly_with_insertions(&[], Limits::default())?;
        assert_eq!(prepared.execution_requirements().offset_count(), 0);
        let requirements = prepared.execution_requirements();
        assert_eq!(prepared.execute(requirements.exact_limits())?, source);
        Ok(())
    }
}
