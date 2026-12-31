//! Cross-format conversion on an opened [`File`].

use litchi_core::{Budget, Resource, ResourceLimit};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use litchi_core::FileFormat;
use litchi_core::atomic::{self, Overwrite};

use crate::{Code, Error, File, Result};

pub use litchi_convert::{
    Category, Finding, Limits, Location, OnLoss, Options, Reason, ReopenLimits, Severity,
};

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
        _ => file.publish(&mut sink).map(|_| ()),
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

fn charge_input(options: &Options, amount: u64) -> Result<()> {
    if amount > options.limits.max_input_bytes {
        return Err(Error::from_conversion(
            litchi_convert::Error::LimitExceeded {
                limit: litchi_convert::LimitKind::InputBytes,
                observed: amount,
                maximum: options.limits.max_input_bytes,
            },
        ));
    }
    if let Some(budget) = &options.budget {
        budget
            .consume(Resource::InputBytes, amount)
            .map_err(|error| Error::from_conversion(litchi_convert::Error::Budget(error)))?;
    }
    Ok(())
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
        if crate::Flavor::template_for_extension(extension).is_some() {
            return Error::new(
                Code::InvalidArgument,
                format!("convert cannot write a .{extension} template"),
            )
            .with_suggestion("convert to a document, then save it as a template in Office");
        }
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
        #[cfg(encrypted_ooxml)]
        if self.protection().is_some() {
            return Err(Error::new(
                Code::DocumentProtected,
                "conversion would remove the document password",
            )
            .with_suggestion("explicitly save a plaintext copy before converting"));
        }
        // Only the explicit upgrade can reserialize a legacy source as XLS.
        #[cfg(feature = "xls")]
        if let Self::Xls(handle) = self
            && target == FileFormat::Xls
            && !options.upgrade_biff8
        {
            handle.refuse_read_only("converting to Xls")?;
        }
        // The legacy readers can supply the Word model for a new document.
        // Publishing back into the read-only source format stays refused.
        #[cfg(feature = "doc")]
        if let Self::Doc(handle) = self
            && !matches!(target, FileFormat::Docx | FileFormat::Odt | FileFormat::Rtf)
        {
            handle.refuse_word6(&format!("converting to {target:?}"))?;
        }
        let mut conversion_options = options.clone();
        // Use the source workbook's external-link bounds unless the caller supplied its own.
        #[cfg(feature = "xls")]
        if let Self::Xls(handle) = self
            && conversion_options.xls_external_link_limits == crate::ExternalLinkLimits::new()
        {
            conversion_options.xls_external_link_limits = handle.external_link_limits();
        }
        let converted =
            if let Some((source, length)) = self.conversion_package(target, &conversion_options)? {
                charge_input(options, length)?;
                let converted = source
                    .convert(target, &conversion_options)
                    .map_err(Error::from_conversion);
                // Lazy OLE streams may have changed while converting a path-backed source.
                match self {
                    Self::Doc(handle) => handle.check_source()?,
                    Self::Ppt(handle) => handle.check_source()?,
                    _ => {},
                }
                let converted = converted?;
                charge_output(options, &converted.output)?;
                converted
            } else if let Some(input) = self.original_conversion_bytes() {
                litchi_convert::convert(input, target, &conversion_options)
                    .map_err(Error::from_conversion)?
            } else {
                let input = snapshot_bytes(self, options)?;
                // The sink charges each input chunk before retaining it.
                conversion_options.budget = None;
                let converted = litchi_convert::convert(&input, target, &conversion_options)
                    .map_err(Error::from_conversion)?;
                charge_output(options, &converted.output)?;
                converted
            };
        Ok(Converted {
            output: converted.output,
            report: converted.report,
            target,
        })
    }

    fn original_conversion_bytes(&self) -> Option<&[u8]> {
        // Owned ODF documents publish their complete input in one write.
        // convert() checks and charges that same length before detection,
        // including for unsupported pairs. A path-backed owner still uses
        // the snapshot sink so its source revision is checked.
        match self {
            #[cfg(feature = "odp")]
            Self::Odp(handle) => handle.conversion_bytes(),
            #[cfg(feature = "ods")]
            Self::Ods(handle) => handle.conversion_bytes(),
            Self::Odt(handle) => handle.conversion_bytes(),
            _ => self.conversion_input()?.get().map(|bytes| bytes.as_slice()),
        }
    }

    pub(crate) fn conversion_input(&self) -> Option<&std::sync::OnceLock<std::sync::Arc<Vec<u8>>>> {
        match self {
            Self::Docx(handle) => Some(handle.conversion_input()),
            Self::Pptx(handle) => Some(handle.conversion_input()),
            Self::Xlsb(handle) => Some(handle.conversion_input()),
            Self::Xlsx(handle) => Some(handle.conversion_input()),
            _ => None,
        }
    }

    fn conversion_package(
        &self,
        target: FileFormat,
        options: &Options,
    ) -> Result<Option<(litchi_convert::opened::Package<'_>, u64)>> {
        use litchi_convert::opened::Package;
        // Custom reader ceilings require admission of the serialized source
        // under that profile, even when its model is already available.
        if options.reopen_limits != ReopenLimits::default() {
            return Ok(None);
        }
        if let Some(bytes) = self.original_conversion_bytes() {
            let package = match (self, target) {
                (Self::Docx(handle), FileFormat::Doc) => {
                    handle.conversion_package().map(Package::Docx)
                },
                (Self::Pptx(handle), FileFormat::Ppt) => {
                    handle.conversion_package().map(Package::Pptx)
                },
                (Self::Xlsx(handle), FileFormat::Xls | FileFormat::Xlsb) => {
                    handle.conversion_package().map(Package::Xlsx)
                },
                (Self::Xlsb(handle), FileFormat::Xls | FileFormat::Xlsx) => {
                    handle.conversion_package().map(Package::Xlsb)
                },
                _ => None,
            };
            return Ok(package.map(|p| (p, bytes.len() as u64)));
        }
        match (self, target) {
            (Self::Doc(handle), FileFormat::Docx) => {
                handle.check_source()?;
                Ok(handle
                    .conversion_package()
                    .map(|p| (Package::Doc(p), p.source_len())))
            },
            (Self::Doc(handle), FileFormat::Odt | FileFormat::Rtf) => {
                // A snapshot charges its budget and reports the first excess
                // chunk as it streams. Keep that path for either bound and
                // for sources whose bytes can change while being read.
                let Some(doc) = handle.conversion_package() else {
                    return Ok(None);
                };
                if options.budget.is_some()
                    || doc.source_len() > options.limits.max_input_bytes
                    || doc.is_flat_file()
                    || !doc.shared_source().is_owned_immutable()
                {
                    return Ok(None);
                }
                Ok(Some((Package::Doc(doc), doc.source_len())))
            },
            (Self::Ppt(handle), target)
                if target == FileFormat::Pptx
                    || (target == FileFormat::Odp && handle.powerpoint95().is_some()) =>
            {
                handle.check_source()?;
                Ok(handle
                    .conversion_package()
                    .zip(handle.retained_source_len())
                    .map(|(p, n)| (p, n as u64)))
            },
            (Self::Ppt(handle), target)
                if target != FileFormat::Ppt
                    && !litchi_convert::is_supported(FileFormat::Ppt, target)
                    && options.budget.is_none() =>
            {
                // A disabled target is refused before decoding the source.
                // Reuse that decision only when byte detection would also
                // select PPT and snapshotting has no input charge to report.
                let Some(Package::Ppt(ppt)) = handle.conversion_package() else {
                    return Ok(None);
                };
                let source = ppt.shared_ole_file();
                if !source.is_owned_immutable()
                    || source.file_size() > options.limits.max_input_bytes
                    || source.file_size() > litchi_cfb::OleFileLimits::DEFAULT_MAX_INPUT_BYTES
                    || !source.exists(&["PowerPoint Document"])
                    || source.exists(&["WordDocument"])
                    || (source.exists(&["EncryptionInfo"]) && source.exists(&["EncryptedPackage"]))
                {
                    return Ok(None);
                }
                Ok(Some((Package::Ppt(ppt), source.file_size())))
            },
            (Self::Xls(handle), FileFormat::Xlsx | FileFormat::Xlsb | FileFormat::Xls) => {
                if target == FileFormat::Xls && !options.upgrade_biff8 {
                    return Ok(None);
                }
                let Some(p) = handle.conversion_package(options.xls_external_link_limits) else {
                    return Ok(None);
                };
                // An eager BIFF reader publishes its retained slice in one
                // write. For older releases that slice is the original file,
                // whose length differs from its in-memory BIFF8 image.
                let mut count = crate::write::Counted {
                    sink: io::sink(),
                    bytes: 0,
                };
                p.write_to(&mut count)?;
                Ok(Some((Package::Xls(p), count.bytes)))
            },
            _ => Ok(None),
        }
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
        let target = if cfg!(feature = "odp")
            && matches!(self, Self::Ppt(handle) if handle.powerpoint95().is_some())
            && destination
                .extension()
                .is_some_and(|ext| ext.eq_ignore_ascii_case("odp"))
        {
            FileFormat::Odp
        } else {
            target_for_path(&destination)?
        };
        let macro_options;
        let xlsm = destination
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("xlsm"));
        let options = if target == FileFormat::Xlsx {
            macro_options = options.clone().xlsm(xlsm);
            &macro_options
        } else {
            options
        };
        let converted = self.convert_to_with(target, options)?;
        let bytes = converted.output;
        atomic::save::<(), Publish, _, _>(
            &destination,
            litchi_core::Durability::default(),
            if options.upgrade_biff8 {
                Overwrite::Refuse
            } else {
                Overwrite::Replace
            },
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

    #[cfg(feature = "odp")]
    #[test]
    fn owned_odp_checks_and_charges_the_complete_input_before_refusing_conversion() {
        let bytes = crate::create(FileFormat::Odp).unwrap().to_bytes().unwrap();
        let length = bytes.len() as u64;
        let file = crate::open_bytes(bytes.clone()).unwrap();
        assert_eq!(file.original_conversion_bytes().unwrap(), bytes);
        for (limit, available) in [(length - 1, 0), (length, length - 1), (length, length)] {
            let budget = Budget::root(
                "ODP conversion",
                BudgetLimits::new(u64::MAX, available, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
            );
            let options = Options::new()
                .limits(Limits::new().max_input_bytes(limit))
                .budget(budget.clone());
            let error = file
                .convert_to_with(FileFormat::Pptx, &options)
                .unwrap_err();
            if limit < length {
                assert!(
                    matches!(error.leaf(), crate::error::Source::Conversion(litchi_convert::Error::LimitExceeded {
                    limit: litchi_convert::LimitKind::InputBytes, observed, maximum
                }) if *observed == length && *maximum == limit)
                );
            } else if available < length {
                assert!(
                    matches!(error.leaf(), crate::error::Source::Conversion(litchi_convert::Error::Budget(reason))
                    if reason.observed == length && reason.limit == available)
                );
            } else {
                let expected = Error::from_conversion(
                    litchi_convert::convert(&bytes, FileFormat::Pptx, &Options::new()).unwrap_err(),
                );
                assert_eq!(error.code(), expected.code());
                assert_eq!(error.to_string(), expected.to_string());
            }
            assert_eq!(
                budget.used(Resource::InputBytes),
                if available == length { length } else { 0 }
            );
            assert_eq!(budget.used(Resource::OutputBytes), 0);
        }
    }

    #[test]
    fn an_edit_replaces_the_byte_openers_conversion_source() {
        let bytes = crate::create(FileFormat::Docx).unwrap().to_bytes().unwrap();
        let allocation = bytes.as_ptr();
        let source = crate::open_bytes(bytes).unwrap();
        assert_eq!(
            source.original_conversion_bytes().unwrap().as_ptr(),
            allocation
        );
        let edited = source
            .add(
                "/body",
                crate::NewNode::new(crate::ElementKind::Paragraph)
                    .prop(crate::keys::TEXT, "updated"),
            )
            .unwrap()
            .file;
        assert!(edited.original_conversion_bytes().is_none());
        let converted = edited.convert_to(FileFormat::Doc).unwrap();
        assert!(
            crate::open_bytes(converted.output)
                .unwrap()
                .text()
                .unwrap()
                .contains("updated")
        );
    }

    #[test]
    fn eager_archive_conversion_uses_the_admitted_package() {
        let open = crate::OpenOptions::new().source_mode(crate::SourceMode::Eager);
        for (source, target) in [
            (FileFormat::Docx, FileFormat::Doc),
            (FileFormat::Pptx, FileFormat::Ppt),
            (FileFormat::Xlsx, FileFormat::Xlsb),
            (FileFormat::Xlsb, FileFormat::Xlsx),
        ] {
            let input = crate::create(source).unwrap().to_bytes().unwrap();
            let options = Options::default();
            let expected = litchi_convert::convert(&input, target, &options).unwrap();
            let file = crate::open_bytes_with(input, &open).unwrap();
            assert!(
                file.conversion_package(target, &options).unwrap().is_some(),
                "{source:?}"
            );
            let converted = file.convert_to_with(target, &options).unwrap();
            assert_eq!(converted.output, expected.output);
            assert_eq!(converted.report, expected.report);
        }
    }

    #[test]
    fn retained_doc_converts_through_the_same_composition_as_a_snapshot() {
        let bytes =
            include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.doc");
        let file = crate::open_bytes(bytes.to_vec()).unwrap();
        for target in [FileFormat::Odt, FileFormat::Rtf] {
            let mut options = Options::new();
            assert!(file.conversion_package(target, &options).unwrap().is_some());
            let expected = litchi_convert::convert(bytes, target, &options).unwrap();
            let actual = file.convert_to_with(target, &options).unwrap();
            assert_eq!(actual.output, expected.output);
            assert_eq!(actual.report, expected.report);
            options.limits.max_input_bytes = 1;
            assert!(file.conversion_package(target, &options).unwrap().is_none());
            assert_eq!(
                file.convert_to_with(target, &options).unwrap_err().code(),
                Code::LimitExceeded
            );
        }
    }

    #[test]
    fn unsupported_ppt_target_preserves_the_snapshot_error_and_limits() {
        let bytes = include_bytes!("../../../test-data/ole/ppt/graph-freeform.ppt");
        let file = crate::open_bytes(bytes.to_vec()).unwrap();
        let mut options = Options::new();
        for target in [FileFormat::Docx, FileFormat::Odp, FileFormat::Ppt] {
            let expected = Error::from_conversion(
                litchi_convert::convert(bytes, target, &options).unwrap_err(),
            );
            let actual = file.convert_to_with(target, &options).unwrap_err();
            assert_eq!(actual.to_string(), expected.to_string());
            assert_eq!(actual.code(), expected.code());
        }
        assert!(
            file.conversion_package(FileFormat::Docx, &options)
                .unwrap()
                .is_some()
        );
        options.limits.max_input_bytes = 1;
        assert!(
            file.conversion_package(FileFormat::Docx, &options)
                .unwrap()
                .is_none()
        );
        assert_eq!(
            file.convert_to_with(FileFormat::Docx, &options)
                .unwrap_err()
                .code(),
            Code::LimitExceeded
        );
    }

    #[test]
    fn an_eager_path_open_retains_its_conversion_input() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("source.docx");
        std::fs::write(
            &path,
            crate::create(FileFormat::Docx).unwrap().to_bytes().unwrap(),
        )
        .unwrap();
        let open = crate::OpenOptions::new().source_mode(crate::SourceMode::Eager);
        let file = crate::open_with(&path, &open).unwrap();
        assert!(
            file.conversion_package(FileFormat::Doc, &Options::default())
                .unwrap()
                .is_some()
        );
    }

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
