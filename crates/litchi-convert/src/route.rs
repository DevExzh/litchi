//! Routing of a format pair to its converter.
//!
//! Each family converts through one intermediate representation (IR):
//! the composition model of `litchi-docx` for word processing, the
//! authoring workbook of `litchi-xlsx` for spreadsheets and the authoring
//! deck of `litchi-pptx` for presentations.
//!
//! The ten native pairs keep their dedicated converters, which wrap the IR
//! with pair-specific steps (the DOC text audits, the XLS pivot caches, the
//! XLSB name rules), so their output never depends on this routing. Every
//! other pair of a family reads the source into the family IR and writes
//! the target out of it. Ordinary conversion without an adapter returns
//! [`Unsupported::NotImplemented`](crate::Unsupported). Strict ODS imports and
//! conversions to or from ODP return [`crate::Error::LossRefused`] before the
//! source is read.

use litchi_core::FileFormat;

use crate::convert::Family;
use crate::error::Result;
#[cfg(not(all(feature = "word", feature = "sheet", feature = "slide")))]
use crate::error::Unsupported;
use crate::options::Options;
use crate::report::Converted;

/// The pairs with a dedicated converter.
pub(crate) const NATIVE_PAIRS: [(FileFormat, FileFormat); 10] = [
    (FileFormat::Doc, FileFormat::Docx),
    (FileFormat::Docx, FileFormat::Doc),
    (FileFormat::Xls, FileFormat::Xlsx),
    (FileFormat::Xls, FileFormat::Xlsb),
    (FileFormat::Xlsx, FileFormat::Xls),
    (FileFormat::Xlsb, FileFormat::Xls),
    (FileFormat::Xlsx, FileFormat::Xlsb),
    (FileFormat::Xlsb, FileFormat::Xlsx),
    (FileFormat::Ppt, FileFormat::Pptx),
    (FileFormat::Pptx, FileFormat::Ppt),
];

/// Whether `source` to `target` has a dedicated converter.
pub(crate) fn is_native(source: FileFormat, target: FileFormat) -> bool {
    NATIVE_PAIRS.contains(&(source, target))
}

/// Converts `input` from `source` into `target`, two distinct formats of
/// `family`: through the pair's dedicated converter when it has one, and
/// through the family IR otherwise.
pub(crate) fn convert(
    family: Family,
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    if is_native(source, target) {
        crate::convert::dispatch(family, source, target, input, options)
    } else {
        through_ir(family, source, target, input, options)
    }
}

/// Converts `input` from `source` into `target` through the IR of
/// `family`.
#[allow(
    unused_variables,
    reason = "a build without some family features leaves their arguments unused"
)]
fn through_ir(
    family: Family,
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    // No independent source check is available for Calc imports or either
    // direction of Impress conversion. Refuse before parsing values, even
    // when the caller has disabled output verification.
    #[cfg(any(feature = "ods", feature = "odp"))]
    if options.on_loss == crate::OnLoss::Fail
        && (matches!(source, FileFormat::Ods | FileFormat::Odp) || target == FileFormat::Odp)
    {
        return Err(unverified(source, target, crate::Category::Other));
    }
    match family {
        #[cfg(feature = "word")]
        Family::Word => word::convert(source, target, input, options),
        #[cfg(feature = "sheet")]
        Family::Sheet => crate::sheet::ir::convert(source, target, input, options),
        #[cfg(feature = "slide")]
        Family::Slide => crate::slide::ir::convert(source, target, input, options),
        #[cfg(not(all(feature = "word", feature = "sheet", feature = "slide")))]
        _ => Err(crate::Error::Unsupported {
            from: source,
            to: target,
            reason: Unsupported::FeatureDisabled,
        }),
    }
}

#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) fn unverified(
    source: FileFormat,
    target: FileFormat,
    category: crate::Category,
) -> crate::Error {
    crate::Error::LossRefused {
        finding: Box::new(crate::Finding::degraded(
            category,
            crate::Location::Document,
            crate::Reason::IndependentSourceVerificationUnavailable {
                source: format!("{source:?}"),
                target: format!("{target:?}"),
            },
        )),
    }
}

/// The word-processing family's route through the composition model.
#[cfg(feature = "word")]
mod word {
    use litchi_core::FileFormat;

    use crate::error::{Error, Result};
    use crate::options::Options;
    use crate::report::Converted;

    pub(super) fn convert(
        source: FileFormat,
        target: FileFormat,
        input: &[u8],
        options: &Options,
    ) -> Result<Converted<Vec<u8>>> {
        #[cfg(feature = "odt")]
        if target == FileFormat::Odt && matches!(source, FileFormat::Doc | FileFormat::Docx) {
            let mut recorder = crate::report::Recorder::new(options);
            let document = crate::word::read_ir(source, target, input, &mut recorder)?;
            let output = crate::word::write_ir(document, source, target, &mut recorder)?;
            return Ok(recorder.finish(output));
        }
        #[cfg(not(feature = "odt"))]
        let _ = (input, options);
        Err(Error::not_implemented(source, target))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::error::{Error, Unsupported};

    #[test]
    fn native_pairs_are_the_dedicated_converters() {
        assert!(is_native(FileFormat::Doc, FileFormat::Docx));
        assert!(is_native(FileFormat::Xlsb, FileFormat::Xlsx));
        assert!(!is_native(FileFormat::Docx, FileFormat::Odt));
        assert!(!is_native(FileFormat::Xlsx, FileFormat::Xlsx));
        for (source, target) in NATIVE_PAIRS {
            assert_ne!(source, target);
        }
    }

    /// A pair of an enabled `OpenDocument` or RTF format passes the pair
    /// check and is refused as not implemented until its adapter lands.
    #[test]
    fn pairs_without_adapters_are_not_implemented() {
        let cases = [
            (FileFormat::Odt, FileFormat::Docx, cfg!(feature = "odt")),
            (FileFormat::Doc, FileFormat::Rtf, cfg!(feature = "rtf")),
            (FileFormat::Ods, FileFormat::Xls, cfg!(feature = "ods")),
            (FileFormat::Odp, FileFormat::Pptx, cfg!(feature = "odp")),
        ];
        for (source, target, enabled) in cases {
            if !enabled {
                continue;
            }
            let family = crate::convert::check_pair(source, target).unwrap();
            let error = convert(family, source, target, b"", &Options::new()).unwrap_err();
            assert!(
                matches!(
                    error,
                    Error::Unsupported {
                        reason: Unsupported::NotImplemented,
                        ..
                    }
                ),
                "{source:?} -> {target:?}: {error}"
            );
        }
    }
}
