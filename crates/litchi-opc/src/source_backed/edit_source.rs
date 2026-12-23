//! Private backing for edited packages whose original file can be truncated.

use super::{
    Arc, AtomicUsize, OnceLock, OpcError, OwnedSource, PreparedTopology, ReadAt, Result,
    SourceBackedPackage, SourceVersion,
};
use std::io;
use std::sync::Weak;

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
        // Once captured, both the ZIP index and raw copies read exclusively
        // from private storage. Normal member reads still verify the ZIP CRC.
        #[cfg(any(unix, windows))]
        if self.source.length > super::SOURCE_PUBLICATION_CHUNK_BYTES as u64
            && let Ok(bytes) = self.copy_to_temporary_file()
        {
            return Ok(EditSource {
                version,
                bytes: Box::new(bytes),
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
        bytes.resize(len, 0);
        self.source.source.read_exact_at(0, &mut bytes)?;
        Ok(EditSource {
            version,
            bytes: Box::new(OwnedSource::new(bytes)),
        })
    }

    #[cfg(any(unix, windows))]
    fn copy_to_temporary_file(&self) -> Result<super::FileSource> {
        let mut file = tempfile::tempfile()?;
        if !self
            .source
            .source
            .try_copy_file(self.source.length, &mut file)?
        {
            self.source_artifact().write_to(&mut file)?;
        }
        Ok(super::FileSource::from_file(file)?)
    }
}

// The package or artifact that owns the index pins the original source until
// it has a private copy. The index itself need not keep a second descriptor.
struct ArchiveInput(Weak<dyn ReadAt>);

impl ArchiveInput {
    fn source(&self) -> io::Result<Arc<dyn ReadAt>> {
        self.0
            .upgrade()
            .ok_or_else(|| io::Error::other("archive input is no longer available"))
    }
}

impl ReadAt for ArchiveInput {
    fn version(&self) -> io::Result<SourceVersion> {
        self.source()?.version()
    }
    fn len(&self) -> io::Result<u64> {
        self.source()?.len()
    }
    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        self.source()?.read_at(offset, output)
    }
}

impl super::SourceSnapshot {
    pub(super) fn for_archive(&self) -> Self {
        Self {
            source: Arc::new(ArchiveInput(Arc::downgrade(&self.source))),
            ..self.clone()
        }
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
