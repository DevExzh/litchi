//! Byte- and file-level entry points.

use std::io::{self, Read as _, Write as _};
use std::path::Path;

use litchi_core::atomic::{self, Overwrite};
use litchi_core::{Durability, FileFormat, Resource};

use crate::error::{Error, LimitKind, Result, Unsupported};
use crate::options::Options;
use crate::report::Converted;

/// The format family a format converts within.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Family {
    Word,
    Sheet,
    Slide,
}

/// The family of `format`. An `OpenDocument` or RTF format joins its family
/// only in a build with its own Cargo feature; without it the format stays
/// outside every family, as in a build that predates its feature.
pub(crate) const fn family(format: FileFormat) -> Option<Family> {
    match format {
        FileFormat::Doc | FileFormat::Docx => Some(Family::Word),
        FileFormat::Odt if cfg!(feature = "odt") => Some(Family::Word),
        FileFormat::Rtf if cfg!(feature = "rtf") => Some(Family::Word),
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb => Some(Family::Sheet),
        FileFormat::Ods if cfg!(feature = "ods") => Some(Family::Sheet),
        FileFormat::Ppt | FileFormat::Pptx => Some(Family::Slide),
        FileFormat::Odp if cfg!(feature = "odp") => Some(Family::Slide),
        _ => None,
    }
}

/// The canonical document extensions and their formats.
const EXTENSIONS: [(&str, FileFormat); 12] = [
    ("doc", FileFormat::Doc),
    ("docx", FileFormat::Docx),
    ("odt", FileFormat::Odt),
    ("rtf", FileFormat::Rtf),
    ("xls", FileFormat::Xls),
    ("xlsx", FileFormat::Xlsx),
    ("xlsm", FileFormat::Xlsx),
    ("xlsb", FileFormat::Xlsb),
    ("ods", FileFormat::Ods),
    ("ppt", FileFormat::Ppt),
    ("pptx", FileFormat::Pptx),
    ("odp", FileFormat::Odp),
];

/// The flat XML and template extensions of the `OpenDocument` formats, and
/// the packaged format each one is a variant of.
const VARIANT_EXTENSIONS: [(&str, FileFormat); 6] = [
    ("fodt", FileFormat::Odt),
    ("ott", FileFormat::Odt),
    ("fods", FileFormat::Ods),
    ("ots", FileFormat::Ods),
    ("fodp", FileFormat::Odp),
    ("otp", FileFormat::Odp),
];

fn lookup(table: &[(&str, FileFormat)], extension: &str) -> Option<FileFormat> {
    table
        .iter()
        .find(|(name, _)| extension.eq_ignore_ascii_case(name))
        .map(|(_, format)| *format)
        .filter(|format| family(*format).is_some())
}

/// The format a file extension names, compared case-insensitively.
///
/// Recognizes the canonical document extensions and `xlsm`, which selects
/// the XLSX family with macro-enabled publication in [`convert_file`].
///
/// ```
/// use litchi_convert::{format_for_extension, FileFormat};
/// assert_eq!(format_for_extension("xlsm"), Some(FileFormat::Xlsx));
/// ```
#[must_use]
pub fn format_for_extension(extension: &str) -> Option<FileFormat> {
    lookup(&EXTENSIONS, extension)
}

/// The packaged `OpenDocument` format whose flat XML or template variant
/// `extension` names, when this build converts that format.
fn variant_for_extension(extension: &str) -> Option<FileFormat> {
    lookup(&VARIANT_EXTENSIONS, extension)
}

/// Whether this build can convert `from` into `to`.
///
/// `false` for a pair outside one family, for the same format twice and for
/// a pair whose Cargo feature is disabled. A pair awaiting an adapter still
/// reports `true`. Ordinary conversion returns [`Unsupported::NotImplemented`].
/// With [`crate::OnLoss::Fail`], enabled ODS imports and conversions to or
/// from ODP return [`Error::LossRefused`]. A pair involving `odt`, `rtf`, `ods` or
/// `odp` needs that format's Cargo feature as well as its family's.
#[must_use]
pub fn is_supported(from: FileFormat, to: FileFormat) -> bool {
    check_pair(from, to).is_ok()
}

pub(crate) fn check_pair(from: FileFormat, to: FileFormat) -> Result<Family> {
    let unsupported = |reason| Error::Unsupported { from, to, reason };
    let (Some(source), Some(target)) = (family(from), family(to)) else {
        return Err(unsupported(Unsupported::NotAPair));
    };
    if source != target {
        return Err(unsupported(Unsupported::NotAPair));
    }
    if from == to {
        return Err(unsupported(Unsupported::SameFormat));
    }
    let enabled = match source {
        Family::Word => cfg!(feature = "word"),
        Family::Sheet => cfg!(feature = "sheet"),
        Family::Slide => cfg!(feature = "slide"),
    };
    if enabled {
        Ok(source)
    } else {
        Err(unsupported(Unsupported::FeatureDisabled))
    }
}

/// Converts an Office document held in memory into `target`.
///
/// The source format is recognized from the bytes: an OLE2 compound file by
/// its host stream, an OPC package by its main part content type, and, in a
/// build with the matching feature, an `OpenDocument` package or flat XML
/// document by its MIME type and an RTF document by its header.
///
/// ```no_run
/// use litchi_convert::{Options, convert};
/// use litchi_core::FileFormat;
///
/// let doc = std::fs::read("report.doc")?;
/// let converted = convert(&doc, FileFormat::Docx, &Options::default())?;
/// std::fs::write("report.docx", &converted.output)?;
/// for finding in converted.report.findings() {
///     eprintln!("{finding}");
/// }
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
///
/// # Errors
///
/// [`Error::UnknownSource`] when the bytes are no document of a format this
/// build converts, [`Error::Unsupported`] for a pair this build cannot
/// convert, and the errors of the pair's converter.
pub fn convert(input: &[u8], target: FileFormat, options: &Options) -> Result<Converted<Vec<u8>>> {
    let input_len = u64::try_from(input.len()).unwrap_or(u64::MAX);
    charge(LimitKind::InputBytes, input_len, options)?;
    let source = match crate::detect::detect_kind(input, options) {
        Some(crate::detect::Detection::Format(format)) => format,
        Some(crate::detect::Detection::Encrypted) => return Err(Error::PasswordRequired),
        None => return Err(Error::UnknownSource),
    };
    let converted = if options.upgrade_biff8 {
        if (source, target) != (FileFormat::Xls, FileFormat::Xls) {
            return Err(Error::Unsupported {
                from: source,
                to: target,
                reason: Unsupported::Biff8UpgradeRequiresXls,
            });
        }
        dispatch(Family::Sheet, source, target, input, options)?
    } else {
        let family = check_pair(source, target);
        #[cfg(all(feature = "legacy-odp", not(feature = "odp")))]
        let family = family.or_else(|error| {
            if (source, target) == (FileFormat::Ppt, FileFormat::Odp)
                && crate::slide::legacy_odp::recognizes(input)
            {
                return Ok(Family::Slide);
            }
            Err(error)
        });
        crate::route::convert(family?, source, target, input, options)?
    };
    let output_len = u64::try_from(converted.output.len()).unwrap_or(u64::MAX);
    charge(LimitKind::OutputBytes, output_len, options)?;
    Ok(converted)
}

/// Converts the Office document at `source` into the format named by the
/// extension of `target`, and writes it there atomically.
///
/// # Errors
///
/// [`Error::UnknownTarget`] when the extension of `target` names no
/// supported format, [`Error::Unsupported`] with
/// [`Unsupported::TargetVariant`] when it names the flat XML or template
/// form of an `OpenDocument` format, [`Error::Io`] when a file cannot be
/// read or written, and the errors of [`convert`].
pub fn convert_file(
    source: impl AsRef<Path>,
    target: impl AsRef<Path>,
    options: &Options,
) -> Result<Converted<()>> {
    let (source, target) = (source.as_ref(), target.as_ref());
    let extension = target.extension().and_then(|extension| extension.to_str());
    // `Err` holds the packaged format of a flat XML or template target.
    let format = match (
        extension.and_then(format_for_extension),
        extension.and_then(variant_for_extension),
    ) {
        (Some(format), _) => Ok(format),
        (None, Some(packaged)) => Err(packaged),
        #[cfg(all(feature = "legacy-odp", not(feature = "odp")))]
        (None, None) if extension.is_some_and(|e| e.eq_ignore_ascii_case("odp")) => {
            Ok(FileFormat::Odp)
        },
        (None, None) => {
            return Err(Error::UnknownTarget {
                path: target.to_path_buf(),
            });
        },
    };
    let io = |path: &Path| {
        let path = path.to_path_buf();
        move |source| Error::Io { path, source }
    };
    let file = litchi_core::source::open_input_file(source).map_err(io(source))?;
    let size = file.metadata().map_err(io(source))?.len();
    check_limit(LimitKind::InputBytes, size, options)?;
    let mut input = Vec::new();
    file.take(options.limits.max_input_bytes.saturating_add(1))
        .read_to_end(&mut input)
        .map_err(io(source))?;
    check_limit(LimitKind::InputBytes, input.len() as u64, options)?;
    let format = format.map_err(|packaged| refuse_variant(&input, packaged, options))?;
    #[cfg(all(feature = "legacy-odp", not(feature = "odp")))]
    if format == FileFormat::Odp && !crate::slide::legacy_odp::recognizes(&input) {
        return Err(Error::UnknownTarget {
            path: target.to_path_buf(),
        });
    }
    let macro_options;
    let xlsm = extension.is_some_and(|ext| ext.eq_ignore_ascii_case("xlsm"));
    let options = if format == FileFormat::Xlsx && options.xlsm != xlsm {
        macro_options = options.clone().xlsm(xlsm);
        &macro_options
    } else {
        options
    };
    let converted = convert(&input, format, options)?;
    atomic::save::<(), Publish, _, _>(
        target,
        Durability::default(),
        if options.upgrade_biff8 {
            Overwrite::Refuse
        } else {
            Overwrite::Replace
        },
        |writer| {
            writer
                .write_all(&converted.output)
                .and_then(|()| writer.flush())
                .map_err(|error| Publish(atomic::Error::Io(error)))
        },
        || Ok(()),
    )
    .map_err(|Publish(error)| match error {
        atomic::Error::Io(source) | atomic::Error::Committed { source } => Error::Io {
            path: target.to_path_buf(),
            source,
        },
        other => Error::Io {
            path: target.to_path_buf(),
            source: io::Error::other(other.to_string()),
        },
    })?;
    Ok(converted.map(|_| ()))
}

/// The refusal of a flat XML or template target whose packaged form is
/// `packaged`, named with the detected source format.
fn refuse_variant(input: &[u8], packaged: FileFormat, options: &Options) -> Error {
    let input_len = u64::try_from(input.len()).unwrap_or(u64::MAX);
    if let Err(error) = check_limit(LimitKind::InputBytes, input_len, options) {
        return error;
    }
    match crate::detect::detect_kind(input, options) {
        Some(crate::detect::Detection::Format(source)) => match check_pair(source, packaged) {
            Ok(_) => Error::Unsupported {
                from: source,
                to: packaged,
                reason: Unsupported::TargetVariant,
            },
            Err(error) => error,
        },
        Some(crate::detect::Detection::Encrypted) => Error::PasswordRequired,
        None => Error::UnknownSource,
    }
}

/// The error type of the atomic publication.
struct Publish(atomic::Error);

impl From<atomic::Error> for Publish {
    fn from(error: atomic::Error) -> Self {
        Self(error)
    }
}

fn check_limit(limit: LimitKind, observed: u64, options: &Options) -> Result<()> {
    let maximum = match limit {
        LimitKind::InputBytes => options.limits.max_input_bytes,
        LimitKind::OutputBytes => options.limits.max_output_bytes,
        LimitKind::EntryBytes => options.reopen_limits.max_entry_bytes,
        LimitKind::XmlAttributes => options.limits.max_xml_attributes as u64,
    };
    if observed > maximum {
        return Err(Error::LimitExceeded {
            limit,
            observed,
            maximum,
        });
    }
    Ok(())
}

fn charge(limit: LimitKind, observed: u64, options: &Options) -> Result<()> {
    check_limit(limit, observed, options)?;
    if let Some(budget) = &options.budget {
        let resource = match limit {
            LimitKind::InputBytes | LimitKind::EntryBytes => Resource::InputBytes,
            LimitKind::OutputBytes => Resource::OutputBytes,
            LimitKind::XmlAttributes => Resource::Objects,
        };
        budget.consume(resource, observed)?;
    }
    Ok(())
}

/// A sequential sink that refuses to retain bytes beyond the conversion's
/// serialized-output ceiling.  Leaf writers may still allocate their typed
/// document model before publication.  This sink bounds the final artifact
/// buffer and is deliberately separate from those model allocations.
#[cfg(any(feature = "word", feature = "sheet", feature = "slide"))]
pub(crate) struct LimitedOutput {
    bytes: Vec<u8>,
    maximum: u64,
    observed: u64,
}

#[cfg(any(feature = "word", feature = "sheet", feature = "slide"))]
impl LimitedOutput {
    pub(crate) fn new(maximum: u64) -> Self {
        Self {
            bytes: Vec::new(),
            maximum,
            observed: 0,
        }
    }

    pub(crate) fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    pub(crate) fn observed(&self) -> u64 {
        self.observed
    }
}

#[cfg(any(feature = "word", feature = "sheet", feature = "slide"))]
impl io::Write for LimitedOutput {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let next = self
            .observed
            .checked_add(u64::try_from(bytes.len()).unwrap_or(u64::MAX))
            .unwrap_or(u64::MAX);
        self.observed = next;
        if next > self.maximum {
            return Err(io::Error::other(
                "conversion serialized-output limit exceeded",
            ));
        }
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(any(feature = "word", feature = "sheet", feature = "slide"))]
pub(crate) fn write_limited<E>(
    options: &Options,
    write: impl FnOnce(&mut LimitedOutput) -> std::result::Result<(), E>,
    map_error: impl FnOnce(E) -> Error,
) -> Result<Vec<u8>> {
    let mut output = LimitedOutput::new(options.limits.max_output_bytes);
    match write(&mut output) {
        Ok(()) => Ok(output.into_bytes()),
        Err(_error) if output.observed() > options.limits.max_output_bytes => {
            Err(Error::LimitExceeded {
                limit: LimitKind::OutputBytes,
                observed: output.observed(),
                maximum: options.limits.max_output_bytes,
            })
        },
        Err(error) => Err(map_error(error)),
    }
}

/// Runs the native converter of a pair; see [`crate::route`].
#[allow(
    unused_variables,
    reason = "a build without some family features leaves their arguments unused"
)]
pub(crate) fn dispatch(
    family: Family,
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    match family {
        #[cfg(feature = "word")]
        Family::Word => crate::word::convert_bytes(source, target, input, options),
        #[cfg(feature = "sheet")]
        Family::Sheet => crate::sheet::convert_bytes(source, target, input, options),
        #[cfg(feature = "slide")]
        Family::Slide => crate::slide::convert_bytes(source, target, input, options),
        #[allow(
            unreachable_patterns,
            reason = "reached only when a family feature is disabled"
        )]
        _ => Err(Error::Unsupported {
            from: source,
            to: target,
            reason: Unsupported::FeatureDisabled,
        }),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(feature = "sheet")]
    #[test]
    fn biff8_upgrade_explains_the_native_refusal_on_both_routes() {
        let source = litchi_xls::Package::new().unwrap();
        let options = Options::new().upgrade_biff8(true);
        let bytes = source.to_bytes().unwrap();
        for result in [
            convert(&bytes, FileFormat::Xls, &options),
            crate::opened::Package::Xls(&source).convert(FileFormat::Xls, &options),
        ] {
            let error = result.unwrap_err();
            let Error::Read {
                source:
                    crate::LeafError::Xls(litchi_xls::package::Error::Reader(
                        litchi_xls::Error::UnsupportedFeature(reason),
                    )),
                ..
            } = &error
            else {
                panic!("expected the legacy upgrade refusal, got {error:?}");
            };
            assert_eq!(error.to_string(), *reason);
            assert!(reason.contains("Excel 4.0 worksheet or Excel 5.0/95 workbook"));
        }
    }

    #[cfg(feature = "sheet")]
    #[test]
    fn upgrade_requires_an_explicit_pair_and_a_new_destination() {
        let input = include_bytes!("../../../test-data/govdocs1/xls/600796.xls");
        let opts = Options::new().upgrade_biff8(true);
        assert!(matches!(
            convert(input, FileFormat::Xls, &Options::new()),
            Err(Error::Unsupported {
                reason: Unsupported::SameFormat,
                ..
            })
        ));
        assert!(matches!(
            convert(input, FileFormat::Xlsx, &opts),
            Err(Error::Unsupported {
                reason: Unsupported::Biff8UpgradeRequiresXls,
                ..
            })
        ));
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("source.xls");
        let target = dir.path().join("upgraded.xls");
        std::fs::write(&source, input).unwrap();
        std::fs::hard_link(&source, &target).unwrap();
        assert!(convert_file(&source, &target, &opts).is_err());
        assert_eq!(std::fs::read(&source).unwrap().as_slice(), input);
        std::fs::remove_file(&target).unwrap();
        let refused = opts
            .clone()
            .on_loss(crate::OnLoss::Fail)
            .limits(crate::Limits::new().max_findings(0));
        assert!(matches!(
            convert_file(&source, &target, &refused),
            Err(Error::LossRefused { .. })
        ));
        assert!(!target.exists());
        let converted = convert_file(
            &source,
            &target,
            &opts.limits(crate::Limits::new().max_findings(0)),
        )
        .unwrap();
        assert!(converted.report.has_dropped());
        assert!(converted.report.findings().is_empty());
        assert!(converted.report.omitted_findings() > 0);
        assert!(
            litchi_xls::Package::open(target)
                .unwrap()
                .legacy_version()
                .is_none()
        );
    }

    #[test]
    fn extensions_map_case_insensitively() {
        assert_eq!(format_for_extension("DOCX"), Some(FileFormat::Docx));
        assert_eq!(format_for_extension("xlsb"), Some(FileFormat::Xlsb));
        assert_eq!(
            format_for_extension("ODT"),
            cfg!(feature = "odt").then_some(FileFormat::Odt)
        );
        assert_eq!(
            format_for_extension("rtf"),
            cfg!(feature = "rtf").then_some(FileFormat::Rtf)
        );
        assert_eq!(
            format_for_extension("ods"),
            cfg!(feature = "ods").then_some(FileFormat::Ods)
        );
        assert_eq!(
            format_for_extension("odp"),
            cfg!(feature = "odp").then_some(FileFormat::Odp)
        );
        for variant in ["fodt", "ott", "fods", "ots", "fodp", "otp", "dotx"] {
            assert_eq!(format_for_extension(variant), None, "{variant}");
        }
    }

    #[test]
    fn pairs_stay_within_one_family() {
        assert!(!is_supported(FileFormat::Doc, FileFormat::Xlsx));
        assert!(!is_supported(FileFormat::Docx, FileFormat::Docx));
        assert_eq!(
            is_supported(FileFormat::Odt, FileFormat::Docx),
            cfg!(feature = "odt")
        );
        assert_eq!(
            is_supported(FileFormat::Doc, FileFormat::Rtf),
            cfg!(feature = "rtf")
        );
        assert_eq!(
            is_supported(FileFormat::Xlsb, FileFormat::Ods),
            cfg!(feature = "ods")
        );
        assert_eq!(
            is_supported(FileFormat::Odp, FileFormat::Ppt),
            cfg!(feature = "odp")
        );
        assert!(!is_supported(FileFormat::Odt, FileFormat::Ods));
        assert!(!is_supported(FileFormat::Rtf, FileFormat::Rtf));
        assert!(!is_supported(FileFormat::Odg, FileFormat::Odp));
        assert_eq!(
            is_supported(FileFormat::Doc, FileFormat::Docx),
            cfg!(feature = "word")
        );
        assert_eq!(
            is_supported(FileFormat::Xlsb, FileFormat::Xls),
            cfg!(feature = "sheet")
        );
        assert_eq!(
            is_supported(FileFormat::Pptx, FileFormat::Ppt),
            cfg!(feature = "slide")
        );
    }

    #[test]
    fn unknown_source_is_refused() {
        let error = convert(b"not an office file", FileFormat::Docx, &Options::new()).unwrap_err();
        assert!(matches!(error, Error::UnknownSource));
    }

    #[test]
    fn encrypted_ooxml_wrapper_reports_password_required() {
        let input =
            include_bytes!("../../../test-data/microsoft-office/excel/excel-encrypted.xlsb");
        let error = convert(input, FileFormat::Xlsx, &Options::new()).unwrap_err();
        assert!(matches!(error, Error::PasswordRequired));
    }

    #[test]
    fn input_ceiling_is_enforced_before_detection() {
        let options = Options::new().limits(crate::Limits::new().max_input_bytes(4));
        let error = convert(b"12345", FileFormat::Docx, &options).unwrap_err();
        assert!(matches!(
            error,
            Error::LimitExceeded {
                limit: LimitKind::InputBytes,
                observed: 5,
                maximum: 4
            }
        ));
    }

    #[cfg(any(feature = "word", feature = "sheet", feature = "slide"))]
    #[test]
    fn serialized_output_ceiling_stops_the_sink_before_retention() {
        use std::io::Write;

        let options = Options::new().limits(crate::Limits::new().max_output_bytes(4));
        let error = write_limited(
            &options,
            |sink| sink.write_all(b"12345"),
            |error| Error::write(FileFormat::Docx, litchi_core::Error::from(error)),
        )
        .unwrap_err();
        assert!(matches!(
            error,
            Error::LimitExceeded {
                limit: LimitKind::OutputBytes,
                observed: 5,
                maximum: 4,
            }
        ));

        let bytes = write_limited(
            &Options::new().limits(crate::Limits::new().max_output_bytes(5)),
            |sink| sink.write_all(b"12345"),
            |error| Error::write(FileFormat::Docx, litchi_core::Error::from(error)),
        )
        .unwrap();
        assert_eq!(bytes, b"12345");
    }

    #[cfg(feature = "word")]
    #[test]
    fn word_conversion_applies_the_serialized_output_ceiling() {
        let source = litchi_doc::Package::new().unwrap().to_bytes().unwrap();
        let options = Options::new().limits(crate::Limits::new().max_output_bytes(0));
        let error = convert(&source, FileFormat::Docx, &options).unwrap_err();
        assert!(matches!(
            error,
            Error::LimitExceeded {
                limit: LimitKind::OutputBytes,
                maximum: 0,
                ..
            }
        ));
    }

    #[cfg(feature = "word")]
    #[test]
    fn shared_output_budget_is_charged_once_and_cumulatively() {
        let source = litchi_doc::Package::new().unwrap().to_bytes().unwrap();
        let baseline = convert(&source, FileFormat::Docx, &Options::new()).unwrap();
        let output_len = u64::try_from(baseline.output.len()).unwrap();
        let budget = litchi_core::Budget::root(
            "conversion-test",
            litchi_core::Limits::new(u64::MAX, u64::MAX, output_len, u64::MAX, u64::MAX, u64::MAX),
        );
        let options = Options::new().budget(budget.clone());
        convert(&source, FileFormat::Docx, &options).unwrap();
        assert_eq!(budget.used(Resource::OutputBytes), output_len);
        let error = convert(&source, FileFormat::Docx, &options).unwrap_err();
        assert!(matches!(error, Error::Budget(_)));
    }

    #[cfg(feature = "sheet")]
    #[test]
    fn sheet_conversion_applies_the_serialized_output_ceiling() {
        let source = litchi_xlsx::Package::new().unwrap().to_bytes().unwrap();
        let options = Options::new().limits(crate::Limits::new().max_output_bytes(0));
        let error = convert(&source, FileFormat::Xls, &options).unwrap_err();
        assert!(matches!(
            error,
            Error::LimitExceeded {
                limit: LimitKind::OutputBytes,
                maximum: 0,
                ..
            }
        ));
    }

    #[cfg(feature = "sheet")]
    #[test]
    fn xlsx_authoring_stream_observes_the_serialized_output_ceiling() {
        let source = litchi_xls::Package::new().unwrap().to_bytes().unwrap();
        let options = Options::new().limits(crate::Limits::new().max_output_bytes(0));
        let error = convert(&source, FileFormat::Xlsx, &options).unwrap_err();
        assert!(matches!(
            error,
            Error::LimitExceeded {
                limit: LimitKind::OutputBytes,
                maximum: 0,
                ..
            }
        ));
    }

    /// A flat XML or template `OpenDocument` target is refused by name; a
    /// build without the format's feature does not know the extension.
    #[test]
    fn flat_and_template_targets_are_refused() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("a.docx");
        std::fs::write(
            &source,
            include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.docx"),
        )
        .unwrap();
        for extension in ["fodt", "OTT"] {
            let target = dir.path().join(format!("b.{extension}"));
            let error = convert_file(&source, &target, &Options::new()).unwrap_err();
            if cfg!(feature = "odt") {
                assert!(
                    matches!(
                        error,
                        Error::Unsupported {
                            from: FileFormat::Docx,
                            to: FileFormat::Odt,
                            reason: Unsupported::TargetVariant,
                        }
                    ),
                    "{extension}: {error}"
                );
            } else {
                assert!(
                    matches!(error, Error::UnknownTarget { .. }),
                    "{extension}: {error}"
                );
            }
            assert!(!target.exists());
        }
    }

    #[cfg(feature = "odt")]
    #[test]
    fn a_cross_family_variant_is_not_a_pair() {
        let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsx");
        assert!(matches!(
            refuse_variant(input, FileFormat::Odt, &Options::new()),
            Error::Unsupported {
                reason: Unsupported::NotAPair,
                ..
            }
        ));
    }

    #[test]
    fn odf_sources_follow_their_feature() {
        let input = include_bytes!("../../../test-data/odf/odt/table-cell-column-span.odt");
        let result = convert(input, FileFormat::Docx, &Options::new());
        #[cfg(feature = "odt")]
        litchi_docx::Package::from_bytes(&result.unwrap().output).unwrap();
        #[cfg(not(feature = "odt"))]
        assert!(matches!(result, Err(Error::UnknownSource)));
    }

    #[test]
    fn unknown_target_extension_is_refused() {
        let dir = tempfile::tempdir().unwrap();
        let error = convert_file(
            dir.path().join("a.doc"),
            dir.path().join("b.txt"),
            &Options::new(),
        )
        .unwrap_err();
        assert!(matches!(error, Error::UnknownTarget { .. }));
    }
}
