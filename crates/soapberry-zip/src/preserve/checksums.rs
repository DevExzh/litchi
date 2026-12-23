//! Verify raw copies from a mutable positional source during publication.

use super::{
    COPY_CHUNK_SIZE, Error, PreservationIndex, PreservationPlan, ReaderAt, ZipOperationAccounting,
    allocation, copy_range,
};
use std::io::{self, Write};

/// Lengths and CRCs of the physical local records and their central headers.
/// These supplement the ZIP checks on decoded payloads. They cover the exact
/// compressed bytes and framing sent to the sink without inflating them again.
#[derive(Debug)]
pub struct CopyChecksums(Vec<Member>);

#[derive(Debug, Default)]
struct Member {
    length: u64,
    local_crc: u32,
    central_crc: u32,
}

impl<R: ReaderAt> PreservationIndex<'_, R> {
    /// Capture checksums once while the source of the decoded parts is current.
    ///
    /// # Errors
    /// Returns a read error on a truncated source or an allocation error if
    /// the per-member checksum table cannot be reserved.
    pub fn copy_checksums(&self) -> Result<CopyChecksums, Error> {
        self.capture(None)
    }

    /// Copy the exact archive while recording checksums for later raw copies.
    ///
    /// # Errors
    /// Returns the errors of [`Self::copy_checksums`] or a sink write failure.
    /// Discard partial output on any error.
    pub fn copy_with_checksums_to(&self, sink: &mut dyn Write) -> Result<CopyChecksums, Error> {
        self.capture(Some(sink))
    }

    fn capture(&self, mut sink: Option<&mut dyn Write>) -> Result<CopyChecksums, Error> {
        let mut members = Vec::new();
        members
            .try_reserve_exact(self.entries.len())
            .map_err(|e| allocation("ZIP copy checksums", e))?;
        let mut scratch = [0; COPY_CHUNK_SIZE];
        let mut accounting = ZipOperationAccounting::default();
        members.resize_with(self.entries.len(), Member::default);
        let mut discard = io::sink();
        let mut end = 0;
        for &index in &self.local_order {
            let entry = &self.entries[index];
            end = entry.local_span.end;
            let local_crc = copy_range(
                self.source,
                &entry.local_span,
                &mut sink.as_deref_mut().unwrap_or(&mut discard),
                &mut scratch,
                &mut accounting,
                true,
            )?;
            members[index] = Member {
                length: entry.local_span.end - entry.local_span.start,
                local_crc,
                central_crc: crate::crc32(&entry.central_bytes),
            };
        }
        if let Some(mut sink) = sink {
            copy_range(
                self.source,
                &(end..self.archive_end_offset),
                &mut sink,
                &mut scratch,
                &mut accounting,
                false,
            )?;
        }
        Ok(CopyChecksums(members))
    }

    /// Publish a plan while checking each copied member against its capture.
    /// Returns `false` before writing anything if the directory no longer
    /// matches. The caller can then regenerate the archive from owned parts.
    ///
    /// # Errors
    /// Returns the errors of [`Self::write_to`], or a checksum error if a
    /// member differs during copying. Discard partial output on any error.
    pub fn write_checked_to(
        &self,
        plan: &PreservationPlan,
        checksums: &CopyChecksums,
        sink: &mut dyn Write,
    ) -> Result<bool, Error> {
        if self.entries.len() != checksums.0.len()
            || self
                .entries
                .iter()
                .zip(&checksums.0)
                .any(|(entry, expected)| {
                    entry.local_span.end - entry.local_span.start != expected.length
                        || crate::crc32(&entry.central_bytes) != expected.central_crc
                })
        {
            return Ok(false);
        }
        self.write_prepared_dyn(
            plan,
            sink,
            &mut ZipOperationAccounting::default(),
            None,
            Some(checksums),
        )?;
        Ok(true)
    }
}

impl CopyChecksums {
    pub(super) fn local_crc(&self, index: usize) -> u32 {
        self.0[index].local_crc
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{ErrorKind, ZipArchive, ZipArchiveWriter, office::ArchiveLimits};

    fn stored(size: usize) -> Vec<u8> {
        let mut writer = ZipArchiveWriter::new(Vec::new());
        writer
            .write_stored_file("media.bin", &vec![3; size])
            .unwrap();
        writer.finish().unwrap()
    }

    fn capture(bytes: &[u8]) -> CopyChecksums {
        let archive = ZipArchive::from_slice(bytes).unwrap().into_zip_archive();
        let index =
            PreservationIndex::new(&archive, &mut [0; 1024], ArchiveLimits::default()).unwrap();
        index.copy_checksums().unwrap()
    }

    #[test]
    fn backup_keeps_physical_order_when_directory_order_differs() {
        let mut writer = ZipArchiveWriter::new(Vec::new());
        writer.write_stored_file("a", b"first").unwrap();
        writer.write_stored_file("b", b"second").unwrap();
        let mut bytes = writer.finish().unwrap();
        let start = bytes.windows(4).position(|w| w == b"PK\x01\x02").unwrap();
        let end = bytes.windows(4).position(|w| w == b"PK\x05\x06").unwrap();
        bytes[start..end].rotate_left((end - start) / 2);
        let archive = ZipArchive::from_slice(bytes.as_slice())
            .unwrap()
            .into_zip_archive();
        let index =
            PreservationIndex::new(&archive, &mut [0; 1024], ArchiveLimits::default()).unwrap();
        let mut copy = Vec::new();
        let checksums = index.copy_with_checksums_to(&mut copy).unwrap();
        assert_eq!(copy, bytes);
        let mut output = Vec::new();
        assert!(
            index
                .write_checked_to(&PreservationPlan::copy_all(&index), &checksums, &mut output)
                .unwrap()
        );
        assert_eq!(output, bytes);
    }

    #[test]
    fn different_directory_declines_before_output() {
        let checksums = capture(&stored(24));
        let archive = ZipArchive::from_slice(stored(25))
            .unwrap()
            .into_zip_archive();
        let index =
            PreservationIndex::new(&archive, &mut [0; 1024], ArchiveLimits::default()).unwrap();
        let mut output = Vec::new();
        assert!(
            !index
                .write_checked_to(&PreservationPlan::copy_all(&index), &checksums, &mut output)
                .unwrap()
        );
        assert!(output.is_empty());
    }

    #[test]
    fn changed_payload_with_identical_header_and_size_fails_checksum() {
        let mut data = stored(COPY_CHUNK_SIZE * 2);
        let checksums = capture(&data);
        data[COPY_CHUNK_SIZE + 20] ^= 1;
        let archive = ZipArchive::from_slice(data).unwrap().into_zip_archive();
        let index =
            PreservationIndex::new(&archive, &mut [0; 1024], ArchiveLimits::default()).unwrap();
        let mut output = Vec::new();
        let err = index
            .write_checked_to(&PreservationPlan::copy_all(&index), &checksums, &mut output)
            .unwrap_err();
        assert!(matches!(err.kind(), ErrorKind::InvalidChecksum { .. }));
        assert!(!output.is_empty());
    }
}
