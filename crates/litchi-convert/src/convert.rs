//! Byte- and file-level entry points.

use std::io::{self, Write as _};
use std::path::Path;

use litchi_core::atomic::{self, Overwrite};
use litchi_core::{Durability, FileFormat, Resource};

use crate::error::{Error, LimitKind, Result, Unsupported};
use crate::options::Options;
use crate::report::Converted;

/// The format family a format converts within.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Family {
    Word,
    Sheet,
    Slide,
}

const fn family(format: FileFormat) -> Option<Family> {
    match format {
        FileFormat::Doc | FileFormat::Docx => Some(Family::Word),
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb => Some(Family::Sheet),
        FileFormat::Ppt | FileFormat::Pptx => Some(Family::Slide),
        _ => None,
    }
}

/// The format a file extension names, compared case-insensitively.
///
/// Only the canonical document extensions are recognized: `doc`, `docx`,
/// `xls`, `xlsx`, `xlsb`, `ppt` and `pptx`. Template and macro-enabled
/// variants are not, because the converters write ordinary documents.
#[must_use]
pub fn format_for_extension(extension: &str) -> Option<FileFormat> {
    const TABLE: [(&str, FileFormat); 7] = [
        ("doc", FileFormat::Doc),
        ("docx", FileFormat::Docx),
        ("xls", FileFormat::Xls),
        ("xlsx", FileFormat::Xlsx),
        ("xlsb", FileFormat::Xlsb),
        ("ppt", FileFormat::Ppt),
        ("pptx", FileFormat::Pptx),
    ];
    TABLE
        .iter()
        .find(|(name, _)| extension.eq_ignore_ascii_case(name))
        .map(|(_, format)| *format)
}

/// Whether this build can convert `from` into `to`.
///
/// `false` for a pair outside one family, for the same format twice and for
/// a pair whose Cargo feature is disabled. A pair whose converter is not
/// implemented yet still reports `true`; it fails with
/// [`Unsupported::NotImplemented`].
#[must_use]
pub fn is_supported(from: FileFormat, to: FileFormat) -> bool {
    check_pair(from, to).is_ok()
}

fn check_pair(from: FileFormat, to: FileFormat) -> Result<Family> {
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
/// its host stream, an OPC package by its main part content type.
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
/// [`Error::UnknownSource`] when the bytes are no OLE2 or OOXML Office
/// document, [`Error::Unsupported`] for a pair this build cannot convert, and
/// the errors of the pair's converter.
pub fn convert(input: &[u8], target: FileFormat, options: &Options) -> Result<Converted<Vec<u8>>> {
    let input_len = u64::try_from(input.len()).unwrap_or(u64::MAX);
    charge(LimitKind::InputBytes, input_len, options)?;
    let source = match crate::detect::detect_kind(input) {
        Some(crate::detect::Detection::Format(format)) => format,
        Some(crate::detect::Detection::Encrypted) => return Err(Error::PasswordRequired),
        None => return Err(Error::UnknownSource),
    };
    let converted = dispatch(check_pair(source, target)?, source, target, input, options)?;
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
/// supported format, [`Error::Io`] when a file cannot be read or written,
/// and the errors of [`convert`].
pub fn convert_file(
    source: impl AsRef<Path>,
    target: impl AsRef<Path>,
    options: &Options,
) -> Result<Converted<()>> {
    let (source, target) = (source.as_ref(), target.as_ref());
    let format = target
        .extension()
        .and_then(|extension| extension.to_str())
        .and_then(format_for_extension)
        .ok_or_else(|| Error::UnknownTarget {
            path: target.to_path_buf(),
        })?;
    let io = |path: &Path| {
        let path = path.to_path_buf();
        move |source| Error::Io { path, source }
    };
    let size = std::fs::metadata(source).map_err(io(source))?.len();
    check_limit(LimitKind::InputBytes, size, options)?;
    let input = std::fs::read(source).map_err(io(source))?;
    let converted = convert(&input, format, options)?;
    atomic::save::<(), Publish, _, _>(
        target,
        Durability::default(),
        Overwrite::Replace,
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
            LimitKind::InputBytes => Resource::InputBytes,
            LimitKind::OutputBytes => Resource::OutputBytes,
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

#[allow(
    unused_variables,
    reason = "a build without some family features leaves their arguments unused"
)]
fn dispatch(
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

    #[test]
    fn extensions_map_case_insensitively() {
        assert_eq!(format_for_extension("DOCX"), Some(FileFormat::Docx));
        assert_eq!(format_for_extension("xlsb"), Some(FileFormat::Xlsb));
        assert_eq!(format_for_extension("odt"), None);
    }

    #[test]
    fn pairs_stay_within_one_family() {
        assert!(!is_supported(FileFormat::Doc, FileFormat::Xlsx));
        assert!(!is_supported(FileFormat::Docx, FileFormat::Docx));
        assert!(!is_supported(FileFormat::Odt, FileFormat::Docx));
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
