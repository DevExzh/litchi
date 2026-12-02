//! Cross-format conversion on an opened [`File`].

use litchi_core::{Budget, Resource, ResourceLimit};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use litchi_core::FileFormat;
use litchi_core::atomic::{self, Overwrite};

use crate::{Code, Error, File, Result};

pub use litchi_convert::{Limits, OnLoss, Options, ReopenLimits};

struct Publish(atomic::Error);

impl From<atomic::Error> for Publish {
    fn from(error: atomic::Error) -> Self {
        Self(error)
    }
}

struct SnapshotSink {
    bytes: Vec<u8>,
    maximum: usize,
    /// The size the snapshot reached when it passed `maximum`.
    exceeded: Option<usize>,
    budget: Option<Budget>,
    budget_error: Option<ResourceLimit>,
}

impl Write for SnapshotSink {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if bytes.len() > self.maximum.saturating_sub(self.bytes.len()) {
            self.exceeded = Some(self.bytes.len().saturating_add(bytes.len()));
            return Err(io::Error::other("conversion input limit exceeded"));
        }
        let amount = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
        if let Some(budget) = &self.budget
            && let Err(error) = budget.consume(Resource::InputBytes, amount)
        {
            self.budget_error = Some(error);
            return Err(io::Error::other("conversion input budget exceeded"));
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
    let mut sink = SnapshotSink {
        bytes: Vec::new(),
        maximum,
        exceeded: None,
        budget: options.budget.clone(),
        budget_error: None,
    };
    let result = match file {
        #[cfg(feature = "xlsx")]
        File::Xlsx(handle) => {
            handle.write_to_with_xml_attribute_limit(&mut sink, options.limits.max_xml_attributes)
        },
        _ => file.write_to(&mut sink).map(|_| ()),
    };
    match result {
        Ok(_) => Ok(sink.bytes),
        // The snapshot is the conversion's input, so its bound is
        // `Limits::max_input_bytes`, as for a file converted from its path.
        Err(_error) if let Some(observed) = sink.exceeded => Err(Error::from_conversion(
            litchi_convert::Error::LimitExceeded {
                limit: litchi_convert::LimitKind::InputBytes,
                observed: u64::try_from(observed).unwrap_or(u64::MAX),
                maximum: options.limits.max_input_bytes,
            },
        )),
        Err(_error) if sink.budget_error.is_some() => Err(Error::from_conversion(
            litchi_convert::Error::Budget(sink.budget_error.take().expect("budget error")),
        )),
        Err(error) => Err(error),
    }
}

fn charge_output(options: &Options, bytes: &[u8]) -> Result<()> {
    let Some(budget) = &options.budget else {
        return Ok(());
    };
    let amount = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
    budget
        .consume(Resource::OutputBytes, amount)
        .map_err(|error| Error::from_conversion(litchi_convert::Error::Budget(error)))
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
        // An Excel 4.0 or Excel 5.0/95 source does not convert to XLS: that
        // would re-serialize the read-only workbook.
        #[cfg(feature = "xls")]
        if let Self::Xls(handle) = self
            && target == FileFormat::Xls
        {
            handle.refuse_read_only("converting to Xls")?;
        }
        // A Word 6.0/95 source converts to DOCX only: any other target would
        // re-serialize it as a DOC or another format the refusal does not
        // cover.
        #[cfg(feature = "doc")]
        if let Self::Doc(handle) = self
            && target != FileFormat::Docx
        {
            handle.refuse_word6(&format!("converting to {target:?}"))?;
        }
        let input = snapshot_bytes(self, options)?;
        // The snapshot sink owns the shared input-byte charge.  The direct
        // converter keeps its public accounting contract, so this operation
        // omits only the shared budget while converting and charges the
        // resulting output below.
        let mut conversion_options = options.clone();
        conversion_options.budget = None;
        // A workbook opened under raised external-link bounds is read again
        // under them, unless the caller chose bounds of its own.
        #[cfg(feature = "xls")]
        if let Self::Xls(handle) = self
            && conversion_options.xls_external_link_limits == litchi_xls::ExternalLinkLimits::new()
        {
            conversion_options.xls_external_link_limits = handle.external_link_limits();
        }
        let converted = litchi_convert::convert(&input, target, &conversion_options)
            .map_err(Error::from_conversion)?;
        charge_output(options, &converted.output)?;
        Ok(Converted {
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
    use litchi_core::Limits as BudgetLimits;

    #[test]
    fn unsupported_family_is_reported_before_publication() {
        let file = crate::create(FileFormat::Docx).unwrap();
        let error = file.convert_to(FileFormat::Xlsx).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }

    #[test]
    fn a_snapshot_past_max_input_bytes_reports_the_conversion_bound() {
        let file = crate::create(FileFormat::Docx).unwrap();
        let options = Options::new().limits(Limits::new().max_input_bytes(16));
        let error = file.convert_to_with(FileFormat::Doc, &options).unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded, "{error:?}");
        assert_eq!(
            error.remedy(),
            Some(crate::error::Remedy::RaiseLimit),
            "{error:?}"
        );
        assert!(
            matches!(
                error.leaf(),
                crate::error::Source::Conversion(litchi_convert::Error::LimitExceeded {
                    limit: litchi_convert::LimitKind::InputBytes,
                    maximum: 16,
                    ..
                })
            ),
            "{error:?}"
        );
    }

    #[test]
    fn export_destination_extension_is_checked() {
        let file = crate::create(FileFormat::Docx).unwrap();
        let error = file.export("converted.txt").unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
    }

    #[test]
    fn snapshot_sink_charges_before_retaining_bytes() {
        let budget = Budget::root(
            "conversion snapshot",
            BudgetLimits::new(u64::MAX, 4, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
        );
        let mut sink = SnapshotSink {
            bytes: Vec::new(),
            maximum: usize::MAX,
            exceeded: None,
            budget: Some(budget.clone()),
            budget_error: None,
        };
        sink.write_all(b"1234").unwrap();
        assert_eq!(sink.bytes, b"1234");
        assert_eq!(budget.used(Resource::InputBytes), 4);
        assert!(sink.write(b"5").is_err());
        assert_eq!(sink.bytes, b"1234");
        assert_eq!(budget.used(Resource::InputBytes), 4);

        let zero = Budget::root(
            "empty conversion snapshot",
            BudgetLimits::new(u64::MAX, 0, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
        );
        let mut sink = SnapshotSink {
            bytes: Vec::new(),
            maximum: usize::MAX,
            exceeded: None,
            budget: Some(zero.clone()),
            budget_error: None,
        };
        sink.write_all(b"").unwrap();
        assert!(sink.write(b"1").is_err());
        assert!(sink.bytes.is_empty());
        assert_eq!(zero.used(Resource::InputBytes), 0);
    }
}
