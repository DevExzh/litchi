//! Immutable positional byte sources.

use std::{
    io,
    sync::{
        Arc,
        atomic::{AtomicU64, Ordering},
    },
};

#[cfg(any(unix, windows))]
mod file;

#[cfg(any(unix, windows))]
pub use file::{FileSource, FileVersionPolicy};

/// Open a regular file for positional I/O.
///
/// # Errors
///
/// Returns the filesystem error or `InvalidInput` for a non-regular file.
#[doc(hidden)]
pub fn open_regular_file(path: impl AsRef<std::path::Path>) -> io::Result<std::fs::File> {
    open_input(path.as_ref(), false)
}

/// Open a stream reader's input. On Unix an explicit process descriptor
/// can supply a pipe, including a shell pipeline redirected to stdin.
///
/// # Errors
///
/// Returns the filesystem error or `InvalidInput` for other special files.
#[doc(hidden)]
pub fn open_input_file(path: impl AsRef<std::path::Path>) -> io::Result<std::fs::File> {
    open_input(path.as_ref(), true)
}

#[cfg(unix)]
fn process_descriptor(path: &std::path::Path) -> bool {
    use std::path::Path;

    path == Path::new("/dev/stdin")
        || (path
            .parent()
            .is_some_and(|p| p == Path::new("/dev/fd") || p == Path::new("/proc/self/fd"))
            && path
                .file_name()
                .is_some_and(|name| name.as_encoded_bytes().iter().all(u8::is_ascii_digit)))
}

fn open_input(path: &std::path::Path, stream: bool) -> io::Result<std::fs::File> {
    let mut options = std::fs::File::options();
    options.read(true);
    #[cfg(unix)]
    {
        use std::os::unix::fs::OpenOptionsExt;

        // Opening a FIFO for reading waits for a writer even before metadata
        // is available. Check the opened handle so symlinks and pathname
        // replacement cannot change the object between validation and use.
        options.custom_flags(libc::O_NONBLOCK | libc::O_NOCTTY);
    }
    let opened = options.open(path);
    #[cfg(target_os = "linux")]
    if let Err(error) = &opened
        && error.kind() == io::ErrorKind::WouldBlock
    {
        // O_NONBLOCK also refuses a regular file under a write lease. Pin
        // the object without opening it for I/O, then wait for the lease
        // on that same, verified regular file.
        use std::os::{fd::AsRawFd, unix::fs::OpenOptionsExt};
        let pinned = regular_file(
            std::fs::File::options()
                .read(true)
                .custom_flags(libc::O_PATH)
                .open(path)?,
        )?;
        return std::fs::File::open(format!("/proc/self/fd/{}", pinned.as_raw_fd()));
    }
    let file = opened?;
    #[cfg(unix)]
    let file = {
        use std::os::unix::fs::FileTypeExt;
        let kind = file.metadata()?.file_type();
        if !(kind.is_file() || stream && kind.is_fifo() && process_descriptor(path)) {
            return Err(non_regular_input());
        }
        restore_blocking(&file)?;
        file
    };
    #[cfg(not(unix))]
    let file = {
        let _ = stream;
        regular_file(file)?
    };
    Ok(file)
}

#[cfg(unix)]
fn restore_blocking(file: &std::fs::File) -> io::Result<()> {
    use std::os::fd::AsRawFd;

    let fd = file.as_raw_fd();
    // SAFETY: the borrowed file owns fd throughout both calls. F_GETFL takes
    // no extra argument and F_SETFL takes the integer status flags.
    let flags = unsafe { libc::fcntl(fd, libc::F_GETFL) };
    if flags == -1 || unsafe { libc::fcntl(fd, libc::F_SETFL, flags & !libc::O_NONBLOCK) } == -1 {
        return Err(io::Error::last_os_error());
    }
    Ok(())
}

fn non_regular_input() -> io::Error {
    io::Error::new(
        io::ErrorKind::InvalidInput,
        "positional filesystem source must be a regular file",
    )
}

fn regular_file(file: std::fs::File) -> io::Result<std::fs::File> {
    if !file.metadata()?.is_file() {
        return Err(non_regular_input());
    }
    Ok(file)
}

static NEXT_SOURCE_ID: AtomicU64 = AtomicU64::new(1);

/// Opaque identity and revision for one stable source snapshot.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[allow(
    clippy::module_name_repetitions,
    reason = "public API name is stable and used by dependent crates; renaming would be a breaking change"
)]
pub struct SourceVersion {
    id: u64,
    revision: u64,
}

impl SourceVersion {
    /// Creates a version token for a custom source adapter.
    ///
    /// The adapter owns the meaning of `id` and must keep it stable for one
    /// source while increasing `revision` whenever observable bytes change.
    #[must_use]
    pub const fn new(id: u64, revision: u64) -> Self {
        Self { id, revision }
    }

    fn fresh() -> Self {
        Self::new(NEXT_SOURCE_ID.fetch_add(1, Ordering::Relaxed), 0)
    }

    /// Opaque process-local source identity.
    #[must_use]
    pub const fn id(self) -> u64 {
        self.id
    }

    /// Source revision captured by the adapter.
    #[must_use]
    pub const fn revision(self) -> u64 {
        self.revision
    }
}

/// Thread-safe immutable positional input.
///
/// Implementations must not maintain a shared cursor. A document records
/// `version()` before work and compares it later when the adapter can detect
/// external mutation.
pub trait ReadAt: Send + Sync {
    /// Returns whether this source is empty.
    ///
    /// # Errors
    ///
    /// Returns the error reported by the underlying adapter's `len`.
    fn is_empty(&self) -> io::Result<bool> {
        self.len().map(|length| length == 0)
    }

    /// Current byte length of the source snapshot.
    ///
    /// # Errors
    ///
    /// Returns the error reported by the underlying adapter.
    fn len(&self) -> io::Result<u64>;

    /// Reads bytes at `offset` without changing shared state.
    ///
    /// # Errors
    ///
    /// Returns the error reported by the underlying adapter.
    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize>;

    /// Try a bounded file-to-file copy from byte zero. A false result leaves
    /// the destination untouched so callers can fall back to positional reads.
    ///
    /// # Errors
    /// Returns an I/O error if the copy fails. Discard any partial output.
    #[doc(hidden)]
    fn try_copy_file(&self, _length: u64, _to: &mut std::fs::File) -> io::Result<bool> {
        Ok(false)
    }

    /// Fills `output` or returns `UnexpectedEof` without panicking.
    ///
    /// # Errors
    ///
    /// Returns `UnexpectedEof` if the source ends before `output` is filled,
    /// `InvalidData` if the adapter reports impossible read counts, or any
    /// error reported by the underlying adapter.
    fn read_exact_at(&self, mut offset: u64, mut output: &mut [u8]) -> io::Result<()> {
        while !output.is_empty() {
            match self.read_at(offset, output) {
                Ok(0) => {
                    return Err(io::Error::new(
                        io::ErrorKind::UnexpectedEof,
                        "positional source ended before the requested range",
                    ));
                },
                Ok(read) => {
                    if read > output.len() {
                        return Err(io::Error::new(
                            io::ErrorKind::InvalidData,
                            "positional source reported more bytes than requested",
                        ));
                    }
                    offset = offset.checked_add(read as u64).ok_or_else(|| {
                        io::Error::new(io::ErrorKind::InvalidInput, "source offset overflow")
                    })?;
                    output = &mut output[read..];
                },
                Err(error) if error.kind() == io::ErrorKind::Interrupted => {},
                Err(error) => return Err(error),
            }
        }
        Ok(())
    }

    /// Returns the adapter's current source identity/revision.
    ///
    /// # Errors
    ///
    /// Returns the error reported by the underlying adapter.
    fn version(&self) -> io::Result<SourceVersion>;
}

/// Move-owned in-memory source with O(1) clones and no source-byte copy.
#[derive(Debug, Clone)]
#[allow(
    clippy::module_name_repetitions,
    reason = "public API name is stable and used by dependent crates; renaming would be a breaking change"
)]
pub struct OwnedSource {
    bytes: Arc<Vec<u8>>,
    version: SourceVersion,
}

impl OwnedSource {
    /// Moves a vector into shared immutable ownership.
    #[must_use]
    pub fn new(bytes: Vec<u8>) -> Self {
        Self {
            bytes: Arc::new(bytes),
            version: SourceVersion::fresh(),
        }
    }

    /// Wraps an existing shared vector without copying its bytes.
    #[must_use]
    pub fn from_arc(bytes: Arc<Vec<u8>>) -> Self {
        Self {
            bytes,
            version: SourceVersion::fresh(),
        }
    }

    /// Direct borrowed access for parsers able to use a contiguous source.
    #[must_use]
    pub fn as_slice(&self) -> &[u8] {
        self.bytes.as_slice()
    }

    /// Return another owner of the immutable source allocation.
    ///
    /// This is used by adapters that move an already indexed owned source
    /// into a second package representation.  Cloning the handle does not
    /// copy the source bytes or reopen the archive.
    #[must_use]
    pub fn shared_bytes(&self) -> Arc<Vec<u8>> {
        Arc::clone(&self.bytes)
    }
}

impl From<Vec<u8>> for OwnedSource {
    fn from(bytes: Vec<u8>) -> Self {
        Self::new(bytes)
    }
}

impl ReadAt for OwnedSource {
    fn len(&self) -> io::Result<u64> {
        u64::try_from(self.bytes.len())
            .map_err(|_err| io::Error::other("source length does not fit u64"))
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        Ok(read_slice_at(self.as_slice(), offset, output))
    }

    fn version(&self) -> io::Result<SourceVersion> {
        Ok(self.version)
    }
}

/// Scoped zero-copy positional view over borrowed bytes.
#[derive(Debug, Clone, Copy)]
#[allow(
    clippy::module_name_repetitions,
    reason = "public API name is stable and used by dependent crates; renaming would be a breaking change"
)]
pub struct SliceSource<'a> {
    bytes: &'a [u8],
    version: SourceVersion,
}

impl<'a> SliceSource<'a> {
    /// Creates a scoped source without copying the bytes.
    #[must_use]
    pub fn new(bytes: &'a [u8]) -> Self {
        Self {
            bytes,
            version: SourceVersion::fresh(),
        }
    }

    /// Returns the borrowed source bytes.
    #[must_use]
    pub const fn as_slice(&self) -> &'a [u8] {
        self.bytes
    }
}

impl ReadAt for SliceSource<'_> {
    fn len(&self) -> io::Result<u64> {
        u64::try_from(self.bytes.len())
            .map_err(|_err| io::Error::other("source length does not fit u64"))
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        Ok(read_slice_at(self.bytes, offset, output))
    }

    fn version(&self) -> io::Result<SourceVersion> {
        Ok(self.version)
    }
}

fn read_slice_at(input: &[u8], offset: u64, output: &mut [u8]) -> usize {
    let Ok(start) = usize::try_from(offset) else {
        return 0;
    };
    let Some(input_slice) = input.get(start..) else {
        return 0;
    };
    let count = input_slice.len().min(output.len());
    output[..count].copy_from_slice(&input_slice[..count]);
    count
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::unwrap_used,
        clippy::expect_used,
        reason = "test assertions panic by design"
    )]

    use super::*;

    #[test]
    fn positional_reads_are_independent() {
        let source = OwnedSource::new(b"abcdef".to_vec());
        let mut first = [0; 2];
        let mut second = [0; 3];

        source.read_exact_at(4, &mut first).expect("valid range");
        source.read_exact_at(1, &mut second).expect("valid range");

        assert_eq!(&first, b"ef");
        assert_eq!(&second, b"bcd");
    }

    #[test]
    fn exact_read_reports_eof() {
        let source = SliceSource::new(b"abc");
        let mut output = [0; 4];
        let error = source
            .read_exact_at(0, &mut output)
            .expect_err("range exceeds source");
        assert_eq!(error.kind(), io::ErrorKind::UnexpectedEof);
    }

    #[test]
    fn owned_clones_keep_snapshot_identity() {
        let source = OwnedSource::new(vec![1, 2, 3]);
        let clone = source.clone();
        assert_eq!(source.version().ok(), clone.version().ok());
        assert!(Arc::ptr_eq(&source.bytes, &clone.bytes));
    }

    #[test]
    fn custom_adapters_can_report_versions() {
        let version = SourceVersion::new(41, 7);
        assert_eq!(version.id(), 41);
        assert_eq!(version.revision(), 7);
    }
}
