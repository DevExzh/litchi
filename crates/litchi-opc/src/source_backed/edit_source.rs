//! Private backing for edited packages whose original file can be truncated.

use super::{
    Arc, AtomicUsize, OnceLock, OpcError, OwnedSource, PRESERVATION_INDEX_STACK_BYTES,
    PreparedTopology, ReadAt, Result, SourceBackedPackage, SourceVersion,
};
use std::io::{self, Write};

#[derive(Default)]
pub(super) struct SourceReads {
    pub(super) depth: AtomicUsize,
    pub(super) retained: OnceLock<Arc<EditSource>>,
}

/// Keep the original source identity for part bindings and reversible edits.
/// Only the edited package switches its version checks to this private copy.
/// The original handle and transactions still fence the external file.
pub(super) struct EditSource {
    version: SourceVersion,
    bytes: Box<dyn ReadAt>,
    pub(super) checksums: Option<soapberry_zip::CopyChecksums>,
}

impl ReadAt for EditSource {
    fn version(&self) -> io::Result<SourceVersion> {
        Ok(self.version)
    }

    fn len(&self) -> io::Result<u64> {
        self.bytes.len()
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        self.bytes.read_at(offset, output)
    }
}

impl SourceBackedPackage {
    /// Retain the physical ZIP once for independent edits of a path-backed file.
    ///
    /// The archive index, catalog and decoded parts remain shared. Large archives
    /// use a private temporary file when available. In-memory and managed sources
    /// keep their existing ownership and execution policies.
    ///
    /// # Errors
    /// Returns a source, allocation or I/O error if capture fails.
    pub fn retain_edit_source(&mut self) -> Result<()> {
        if self.fingerprint_memo.is_some() || self.cache.is_managed() {
            return Ok(());
        }
        self.source.ensure_current()?;
        let retained = &self.source.monitor_reads.retained;
        let source = if let Some(source) = retained.get() {
            source
        } else {
            self.disable_read_ahead_for_publication()?;
            let copy = self.finish_stage(self.capture_edit_source())?;
            retained.get_or_init(|| Arc::new(copy))
        };
        self.source.source = source.clone();
        Ok(())
    }

    fn capture_edit_source(&self) -> Result<EditSource> {
        let version = self.source.version;
        let mut scratch = [0; PRESERVATION_INDEX_STACK_BYTES];
        let index = self
            .archive
            .preservation_index(&mut scratch, self.limits.zip_limits())
            .ok()
            .filter(|index| index.archive_end_offset() == self.source.length);
        let copy = |sink: &mut dyn Write| -> Result<_> {
            if let Some(index) = &index {
                return Ok(Some(index.copy_with_checksums_to(sink)?));
            }
            // Keep the original publication policy for unusual ZIP layouts.
            self.source_artifact().write_to(sink)?;
            Ok(None)
        };
        // A document edit can preserve large pictures without ever decoding
        // them. Keep that property even when the input file ceases to exist.
        #[cfg(any(unix, windows))]
        if self.source.length > super::SOURCE_PUBLICATION_CHUNK_BYTES as u64
            && let Ok(mut file) = tempfile::tempfile()
            && let Ok(checksums) = copy(&mut file)
            && let Ok(bytes) = super::FileSource::from_file(file)
        {
            return Ok(EditSource {
                version,
                bytes: Box::new(bytes),
                checksums,
            });
        }
        let len = usize::try_from(self.source.length).map_err(|_| {
            super::overlay_unavailable("source archive is too large for this platform")
        })?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(len)
            .map_err(|source| OpcError::Allocation {
                resource: "OPC edit source",
                source,
            })?;
        let checksums = copy(&mut bytes)?;
        Ok(EditSource {
            version,
            bytes: Box::new(OwnedSource::new(bytes)),
            checksums,
        })
    }
}

impl PreparedTopology {
    /// Retain the base archive for independent publication of this revision.
    ///
    /// # Errors
    /// Returns the errors of [`SourceBackedPackage::retain_edit_source`].
    pub fn retain_edit_source(&mut self) -> Result<()> {
        self.package.retain_edit_source()
    }
}
