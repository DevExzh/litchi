//! Cross-format conversion on an opened [`File`].

use std::io::{self, Write};
use std::path::{Path, PathBuf};
use std::sync::{
    Arc,
    atomic::{AtomicBool, Ordering},
};

use litchi_core::FileFormat;
use litchi_core::atomic::{self, Overwrite};

use crate::{Code, Error, File, Result};

pub use litchi_convert::{Limits, OnLoss, Options};

struct Publish(atomic::Error);

impl From<atomic::Error> for Publish {
    fn from(error: atomic::Error) -> Self {
        Self(error)
    }
}

struct SnapshotSink {
    bytes: Vec<u8>,
    maximum: usize,
    exceeded: Arc<AtomicBool>,
}

impl Write for SnapshotSink {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if bytes.len() > self.maximum.saturating_sub(self.bytes.len()) {
            self.exceeded.store(true, Ordering::Relaxed);
            return Err(io::Error::other("conversion input limit exceeded"));
        }
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn snapshot_bytes(file: &File, options: &Options) -> Result<Vec<u8>> {
    let maximum = usize::try_from(options.limits.max_input_bytes).unwrap_or(usize::MAX);
    let exceeded = Arc::new(AtomicBool::new(false));
    let mut sink = SnapshotSink {
        bytes: Vec::new(),
        maximum,
        exceeded: Arc::clone(&exceeded),
    };
    match file.write_to(&mut sink) {
        Ok(_) => Ok(sink.bytes),
        Err(_error) if exceeded.load(Ordering::Relaxed) => Err(Error::new(
            Code::LimitExceeded,
            "conversion input limit exceeded while serializing the edited snapshot",
        )),
        Err(error) => Err(error),
    }
}

/// The result of converting an opened file in memory.
#[derive(Debug)]
pub struct Converted {
    /// Serialized bytes in the requested target format.
    pub output: Vec<u8>,
    /// Fidelity findings reported by the family converter.
    pub report: litchi_convert::Report,
    /// Target format used for serialization.
    pub target: FileFormat,
}

/// The result of exporting an opened file to a path.
#[derive(Debug)]
pub struct Exported {
    /// Destination path.
    pub path: PathBuf,
    /// Fidelity findings reported by the family converter.
    pub report: litchi_convert::Report,
    /// Target format used for serialization.
    pub target: FileFormat,
}

fn target_for_path(path: &Path) -> Result<FileFormat> {
    let extension = path
        .extension()
        .and_then(|value| value.to_str())
        .ok_or_else(|| {
            Error::new(
                Code::InvalidArgument,
                "the export destination needs a supported Office extension",
            )
        })?;
    litchi_convert::format_for_extension(extension).ok_or_else(|| {
        Error::new(
            Code::InvalidArgument,
            format!("unsupported export extension `{extension}`"),
        )
    })
}

impl File {
    /// Convert this snapshot into another supported format in memory.
    pub fn convert_to(&self, target: FileFormat) -> Result<Converted> {
        self.convert_to_with(target, &Options::new())
    }

    /// Convert this snapshot with explicit family-converter options.
    pub fn convert_to_with(&self, target: FileFormat, options: &Options) -> Result<Converted> {
        if let Self::Locked(locked) = self {
            return Err(locked.read_error());
        }
        if let Self::Signed(signed) = self {
            return Err(signed
                .file()
                .format()
                .map(Error::signed)
                .unwrap_or_else(|| {
                    Error::new(
                        Code::DocumentProtected,
                        "the signed document must be explicitly unsigned before conversion",
                    )
                }));
        }
        let input = snapshot_bytes(self, options)?;
        litchi_convert::convert(&input, target, options)
            .map_err(Error::from_conversion)
            .map(|converted| Converted {
                output: converted.output,
                report: converted.report,
                target,
            })
    }

    /// Convert and publish this snapshot atomically to the destination path.
    pub fn export(&self, path: impl AsRef<Path>) -> Result<Exported> {
        self.export_with(path, &Options::new())
    }

    /// Convert and publish this snapshot with explicit family-converter options.
    pub fn export_with(&self, path: impl AsRef<Path>, options: &Options) -> Result<Exported> {
        if let Self::Locked(locked) = self {
            return Err(locked.read_error());
        }
        if let Self::Signed(signed) = self {
            return Err(signed
                .file()
                .format()
                .map(Error::signed)
                .unwrap_or_else(|| {
                    Error::new(
                        Code::DocumentProtected,
                        "the signed document must be explicitly unsigned before conversion",
                    )
                }));
        }
        let destination = path.as_ref().to_path_buf();
        let target = target_for_path(&destination)?;
        let converted = self.convert_to_with(target, options)?;
        let bytes = converted.output;
        atomic::save::<(), Publish, _, _>(
            &destination,
            litchi_core::Durability::default(),
            Overwrite::Replace,
            |writer| {
                use std::io::Write as _;
                writer
                    .write_all(&bytes)
                    .and_then(|()| writer.flush())
                    .map_err(|error| Publish(atomic::Error::Io(error)))
            },
            || Ok(()),
        )
        .map_err(|Publish(error)| Error::from_publication(error, target))?;
        Ok(Exported {
            path: destination,
            report: converted.report,
            target,
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unsupported_family_is_reported_before_publication() {
        let file = crate::create(FileFormat::Docx).unwrap();
        let error = file.convert_to(FileFormat::Xlsx).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }

    #[test]
    fn export_destination_extension_is_checked() {
        let file = crate::create(FileFormat::Docx).unwrap();
        let error = file.export("converted.txt").unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
    }
}
