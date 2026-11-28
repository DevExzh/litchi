//! PPT <-> PPTX conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod model;
mod ppt_read;
mod ppt_write;
mod pptx;
mod presets;

use litchi_core::FileFormat;

use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

fn bounded_usize(value: u64) -> Result<usize> {
    usize::try_from(value).map_err(|_| {
        Error::read(
            FileFormat::Ppt,
            litchi_ppt::Error::InvalidFormat(
                "reopen limit exceeds the platform addressable range".to_owned(),
            ),
        )
    })
}

fn ppt_open_options(options: &Options) -> Result<litchi_ppt::OpenOptions<'static>> {
    let limits = &options.reopen_limits;
    let limits = litchi_ppt::SourceLimits::builder()
        .max_input_bytes(bounded_usize(limits.max_input_bytes)?)
        .map_err(|error| Error::read(FileFormat::Ppt, error))?
        .max_entry_bytes(bounded_usize(limits.max_entry_bytes)?)
        .map_err(|error| Error::read(FileFormat::Ppt, error))?
        .max_aggregate_bytes(bounded_usize(limits.max_aggregate_bytes)?)
        .map_err(|error| Error::read(FileFormat::Ppt, error))?
        .build()
        .map_err(|error| Error::read(FileFormat::Ppt, error))?;
    Ok(litchi_ppt::OpenOptions::default().source_limits(limits))
}

fn pptx_open_options(options: &Options) -> Result<litchi_pptx::OpenOptions> {
    let limits = &options.reopen_limits;
    let limits = litchi_pptx::SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes)
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?
        .max_entry_bytes(limits.max_entry_bytes)
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?
        .max_aggregate_bytes(limits.max_aggregate_bytes)
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?
        .build()
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?;
    Ok(litchi_pptx::OpenOptions::default().source_limits(limits))
}

/// Converts a PPT presentation into a PPTX package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn ppt_to_pptx(
    source: &litchi_ppt::Package,
    options: &Options,
) -> Result<Converted<litchi_pptx::Package>> {
    let mut recorder = Recorder::new(options);
    let deck = ppt_read::read(source, &mut recorder)?;
    let output = pptx::write(deck, &mut recorder)?;
    Ok(recorder.finish(output))
}

/// Converts a PPTX package into a PPT presentation.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn pptx_to_ppt(
    source: &litchi_pptx::Package,
    options: &Options,
) -> Result<Converted<litchi_ppt::Package>> {
    let mut recorder = Recorder::new(options);
    let deck = pptx::read(source, &mut recorder)?;
    let output = ppt_write::write(&deck, &mut recorder)?;
    Ok(recorder.finish(output))
}

/// Reads `input` as `source`, converts it and serializes it as `target`.
pub(crate) fn convert_bytes(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    match (source, target) {
        (FileFormat::Ppt, FileFormat::Pptx) => {
            let package =
                litchi_ppt::Package::from_bytes_with_options(input, ppt_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            ppt_to_pptx(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Pptx, FileFormat::Ppt) => {
            let package =
                litchi_pptx::Package::from_bytes_with_options(input, pptx_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            pptx_to_ppt(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        _ => Err(Error::Unsupported {
            from: source,
            to: target,
            reason: Unsupported::NotAPair,
        }),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn empty_presentations_convert_both_ways() {
        let mut builder = litchi_ppt::Builder::new();
        builder.add_slide().unwrap();
        let ppt = builder.build().unwrap();
        let pptx = ppt_to_pptx(&ppt, &Options::new()).unwrap().output;
        assert_eq!(pptx.presentation().unwrap().slide_count().unwrap(), 1);
        let back = pptx_to_ppt(&pptx, &Options::new()).unwrap().output;
        assert_eq!(back.presentation().unwrap().slide_count(), 1);
        let empty = litchi_pptx::Package::new().unwrap();
        let ppt = pptx_to_ppt(&empty, &Options::new()).unwrap().output;
        assert_eq!(ppt.presentation().unwrap().slide_count(), 0);
    }

    #[test]
    fn reopen_limits_reach_both_slide_readers() {
        let mut builder = litchi_ppt::Builder::new();
        builder.add_slide().unwrap();
        let ppt = builder.build().unwrap();
        let ppt_bytes = ppt.to_bytes().unwrap();
        let options = Options::new().reopen_limits(
            crate::ReopenLimits::new()
                .max_input_bytes(u64::MAX)
                .max_entry_bytes(1),
        );
        let error = convert_bytes(FileFormat::Ppt, FileFormat::Pptx, &ppt_bytes, &options)
            .expect_err("the selected PPT entry ceiling must be enforced");
        assert!(matches!(
            error,
            Error::Read {
                format: FileFormat::Ppt,
                ..
            }
        ));

        let pptx = litchi_pptx::Package::new().unwrap();
        let pptx_bytes = pptx.to_bytes().unwrap();
        let error = convert_bytes(FileFormat::Pptx, FileFormat::Ppt, &pptx_bytes, &options)
            .expect_err("the selected PPTX entry ceiling must be enforced");
        assert!(matches!(
            error,
            Error::Read {
                format: FileFormat::Pptx,
                ..
            }
        ));
    }
}
