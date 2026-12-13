//! The presentation family's route through its intermediate
//! representation: read any slide format into the [`Deck`](super::model::Deck) and write any
//! slide format out of it.
//!
//! The native pairs (see [`crate::route`]) keep their own converters; this
//! route serves every other pair of the family.

use litchi_core::FileFormat;

use super::model::SourceDeck;
use super::{powerpoint95, ppt_open_options, ppt_read, ppt_write, pptx, pptx_open_options};
use crate::convert::write_limited;
use crate::error::{Error, Result};
use crate::options::Options;
use crate::report::{Converted, Recorder};

#[cfg(feature = "odp")]
mod equivalence;

/// Whether this build reads `format` into the deck model.
pub(crate) const fn reads(format: FileFormat) -> bool {
    matches!(format, FileFormat::Ppt | FileFormat::Pptx)
        || (cfg!(feature = "odp") && matches!(format, FileFormat::Odp))
}

/// Whether this build writes `format` out of the deck model.
pub(crate) const fn writes(format: FileFormat) -> bool {
    matches!(format, FileFormat::Ppt | FileFormat::Pptx)
        || (cfg!(feature = "odp") && matches!(format, FileFormat::Odp))
}

/// Converts `input` from `source` into `target` through the deck model.
///
/// # Errors
///
/// [`Error::Unsupported`] with
/// [`Unsupported::NotImplemented`](crate::Unsupported::NotImplemented)
/// before the source is read when `source` has no reader or `target` no
/// writer yet, and the errors of the reader and the writer.
pub(crate) fn convert(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    if !reads(source) || !writes(target) {
        return Err(Error::not_implemented(source, target));
    }
    let mut recorder = Recorder::new(options);
    let deck = read(source, target, input, &mut recorder)?;
    let result = write(deck, source, target, recorder)?;
    #[cfg(feature = "odp")]
    if options.on_loss == crate::OnLoss::Fail
        && source == FileFormat::Odp
        && target == FileFormat::Pptx
    {
        crate::shared::odf::equivalence::verify(options, |rec| {
            equivalence::check(input, &result.output, rec)
        })?;
    }
    Ok(result)
}

/// Reads `input` as `source` into the deck model, recording what the model
/// leaves out.
fn read(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    recorder: &mut Recorder<'_>,
) -> Result<SourceDeck> {
    match source {
        #[cfg(feature = "odp")]
        FileFormat::Odp => super::odp::read(input, target, recorder),
        FileFormat::Ppt => {
            let open = ppt_open_options(recorder.options())?;
            match litchi_ppt::Package::from_bytes_with_options(input, open) {
                Ok(package) => ppt_read::read(&package, recorder),
                // A release older than PowerPoint 97 has its own reader, as
                // on the native PPT route.
                Err(error @ litchi_ppt::Error::UnsupportedVersion { .. }) => {
                    match litchi_ppt::powerpoint95::Presentation::from_bytes_with_options(
                        input, open,
                    ) {
                        Ok(presentation) => {
                            powerpoint95::read(&presentation, recorder).map(Into::into)
                        },
                        Err(litchi_ppt::Error::InvalidFormat(_)) => Err(Error::read(source, error)),
                        Err(failure) => Err(Error::read(source, failure)),
                    }
                },
                Err(error) => Err(Error::read(source, error)),
            }
        },
        FileFormat::Pptx => {
            let package = litchi_pptx::Package::from_bytes_with_options(
                input,
                pptx_open_options(recorder.options())?,
            )
            .map_err(|error| Error::read(source, error))?;
            pptx::read(&package, target, recorder).map(Into::into)
        },
        _ => Err(Error::not_implemented(source, target)),
    }
}

/// Writes `deck` as `target` and serializes it under the output ceiling.
fn write(
    deck: SourceDeck,
    source: FileFormat,
    target: FileFormat,
    mut recorder: Recorder<'_>,
) -> Result<Converted<Vec<u8>>> {
    let options = recorder.options();
    #[cfg(feature = "odp")]
    let expected = (options.verify_output
        && !(source == FileFormat::Odp
            && target == FileFormat::Pptx
            && options.on_loss == crate::OnLoss::Fail)
        && (source == FileFormat::Odp || target == FileFormat::Odp))
        .then(|| super::odp::SlideText::capture(&deck.deck));
    let output = match target {
        #[cfg(feature = "odp")]
        FileFormat::Odp => super::odp::write(deck, &mut recorder)?,
        FileFormat::Pptx => {
            let pkg = pptx::write(deck, &mut recorder)?;
            write_limited(
                options,
                |sink| pkg.write_to(sink),
                |e| Error::write(target, e),
            )?
        },
        FileFormat::Ppt => {
            let pkg = ppt_write::write(&deck.deck, &mut recorder)?;
            write_limited(
                options,
                |sink| pkg.write_to(sink),
                |e| Error::write(target, e),
            )?
        },
        _ => return Err(Error::not_implemented(source, target)),
    };
    #[cfg(feature = "odp")]
    if let Some(expected) = expected {
        let mut opts = options.clone().on_loss(crate::OnLoss::Degrade);
        // This full re-open checks the written text. Its scratch report is never published.
        opts.limits.max_findings = 0;
        let reopened = read(target, source, &output, &mut Recorder::new(&opts))?;
        super::odp::SlideText::compare(&expected, &reopened.deck, &mut recorder)?;
    }
    Ok(recorder.finish(output))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fixture(name: &str) -> Vec<u8> {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/powerpoint")
            .join(name);
        std::fs::read(&path).unwrap_or_else(|error| panic!("{}: {error}", path.display()))
    }

    /// Both native pairs have no pair-specific step, so the deck route
    /// produces their bytes and report.
    #[test]
    fn the_model_route_matches_the_native_pairs() {
        for (source, target, extension) in [
            (FileFormat::Ppt, FileFormat::Pptx, "ppt"),
            (FileFormat::Pptx, FileFormat::Ppt, "pptx"),
        ] {
            let input = fixture(&format!("powerpoint-text-table.{extension}"));
            let options = Options::new();
            let native = super::super::convert_bytes(source, target, &input, &options).unwrap();
            let routed = convert(source, target, &input, &options).unwrap();
            assert_eq!(native.output, routed.output, "{source:?} -> {target:?}");
            assert_eq!(
                native.report.findings(),
                routed.report.findings(),
                "{source:?} -> {target:?}"
            );
        }
    }

    #[test]
    fn identity_routes_reopen() {
        for (format, extension) in [(FileFormat::Ppt, "ppt"), (FileFormat::Pptx, "pptx")] {
            let input = fixture(&format!("powerpoint-text-table.{extension}"));
            let routed = convert(format, format, &input, &Options::new()).unwrap();
            assert_eq!(
                crate::detect::detect(&routed.output),
                Some(format),
                "{format:?}"
            );
        }
    }

    #[cfg(not(feature = "odp"))]
    #[test]
    fn a_format_without_an_adapter_is_refused_before_reading() {
        for (source, target) in [
            (FileFormat::Odp, FileFormat::Pptx),
            (FileFormat::Ppt, FileFormat::Odp),
        ] {
            let error = convert(source, target, b"", &Options::new()).unwrap_err();
            assert!(
                matches!(
                    error,
                    Error::Unsupported {
                        reason: crate::Unsupported::NotImplemented,
                        ..
                    }
                ),
                "{source:?} -> {target:?}: {error}"
            );
        }
    }
}
