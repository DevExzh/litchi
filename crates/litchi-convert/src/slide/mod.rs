//! PPT <-> PPTX conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod model;
mod ppt_read;
mod ppt_write;
mod pptx_read;
mod pptx_write;
mod presets;
mod xml;

use litchi_core::FileFormat;

use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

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
    let output = pptx_write::write(&deck, &mut recorder)?;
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
    let deck = pptx_read::read(source, &mut recorder)?;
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
            let package = litchi_ppt::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            ppt_to_pptx(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Pptx, FileFormat::Ppt) => {
            let package = litchi_pptx::Package::from_bytes(input)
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

    fn assert_not_implemented<T>(result: Result<T>, from: FileFormat, to: FileFormat) {
        assert!(matches!(
            result,
            Err(Error::Unsupported { from: f, to: t, reason: Unsupported::NotImplemented })
                if f == from && t == to
        ));
    }

    #[test]
    fn ppt_to_pptx_is_not_implemented_yet() {
        let source = litchi_ppt::Package::new().unwrap();
        assert_not_implemented(
            ppt_to_pptx(&source, &Options::new()),
            FileFormat::Ppt,
            FileFormat::Pptx,
        );
    }

    #[test]
    fn pptx_to_ppt_is_not_implemented_yet() {
        let source = litchi_pptx::Package::new().unwrap();
        assert_not_implemented(
            pptx_to_ppt(&source, &Options::new()),
            FileFormat::Pptx,
            FileFormat::Ppt,
        );
    }
}
