//! Cross-format conversion on an opened [`File`].

use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};

use litchi_core::FileFormat;

use crate::{Code, Error, File, Result};

pub use litchi_convert::{Limits, OnLoss, Options};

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

fn convert_error(error: litchi_convert::Error, target: FileFormat) -> Error {
    let code = match &error {
        litchi_convert::Error::UnknownSource => Code::UnsupportedFormat,
        litchi_convert::Error::UnknownTarget { .. } => Code::InvalidArgument,
        litchi_convert::Error::Unsupported { .. } => Code::UnsupportedCapability,
        litchi_convert::Error::Read { .. } => Code::CorruptFile,
        litchi_convert::Error::Write { .. } => Code::InternalError,
        litchi_convert::Error::LossRefused { .. } => Code::UnsupportedCapability,
        litchi_convert::Error::LimitExceeded { .. } | litchi_convert::Error::Budget(_) => {
            Code::LimitExceeded
        },
        litchi_convert::Error::Io { .. } => Code::IoError,
        _ => Code::InternalError,
    };
    Error::new(code, error.to_string()).with_format(target)
}

fn extension(format: FileFormat) -> Option<&'static str> {
    Some(match format {
        FileFormat::Doc => "doc",
        FileFormat::Docx => "docx",
        FileFormat::Xls => "xls",
        FileFormat::Xlsx => "xlsx",
        FileFormat::Xlsb => "xlsb",
        FileFormat::Ppt => "ppt",
        FileFormat::Pptx => "pptx",
        _ => return None,
    })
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

fn snapshot_path(file: &File) -> Result<PathBuf> {
    let format = file.format().ok_or_else(|| {
        Error::new(
            Code::UnsupportedFormat,
            "the file has no convertible format",
        )
    })?;
    let extension = extension(format).ok_or_else(|| {
        Error::new(
            Code::UnsupportedCapability,
            "this format cannot be used as a conversion source",
        )
    })?;
    static NEXT: AtomicU64 = AtomicU64::new(0);
    let sequence = NEXT.fetch_add(1, Ordering::Relaxed);
    let path = std::env::temp_dir().join(format!(
        "litchi-convert-{}-{}.{}",
        std::process::id(),
        sequence,
        extension
    ));
    let _ = file.save_as(&path)?;
    Ok(path)
}

impl File {
    /// Convert this snapshot into another supported format in memory.
    #[must_use]
    pub fn convert_to(&self, target: FileFormat) -> Result<Converted> {
        self.convert_to_with(target, &Options::new())
    }

    /// Convert this snapshot with explicit family-converter options.
    pub fn convert_to_with(&self, target: FileFormat, options: &Options) -> Result<Converted> {
        let source = snapshot_path(self)?;
        let result = (|| {
            let input = std::fs::read(&source).map_err(Error::from)?;
            litchi_convert::convert(&input, target, options)
                .map_err(|error| convert_error(error, target))
                .map(|converted| Converted {
                    output: converted.output,
                    report: converted.report,
                    target,
                })
        })();
        let _ = std::fs::remove_file(&source);
        result
    }

    /// Convert and publish this snapshot atomically to the destination path.
    pub fn export(&self, path: impl AsRef<Path>) -> Result<Exported> {
        self.export_with(path, &Options::new())
    }

    /// Convert and publish this snapshot with explicit family-converter options.
    pub fn export_with(&self, path: impl AsRef<Path>, options: &Options) -> Result<Exported> {
        let destination = path.as_ref().to_path_buf();
        let target = target_for_path(&destination)?;
        let source = snapshot_path(self)?;
        let result = litchi_convert::convert_file(&source, &destination, options)
            .map(|converted| Exported {
                path: destination,
                report: converted.report,
                target,
            })
            .map_err(|error| convert_error(error, target));
        let _ = std::fs::remove_file(&source);
        result
    }
}
