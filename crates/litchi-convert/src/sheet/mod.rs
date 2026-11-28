//! XLS <-> XLSX, XLS <-> XLSB and XLSX <-> XLSB conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

#![allow(dead_code, reason = "the converters land direction by direction")]

mod formula;
mod model;
mod numfmt;
mod opc;
mod xls;
mod xlsx;

use litchi_core::FileFormat;

use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

/// Converts an XLS workbook into an XLSX package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn xls_to_xlsx(
    source: &litchi_xls::Package,
    options: &Options,
) -> Result<Converted<litchi_xlsx::Package>> {
    let mut recorder = Recorder::new(options);
    let workbook = xls::read::read(source, &mut recorder)?;
    let bytes = xlsx::write::write(&workbook, &mut recorder)?;
    let package = litchi_xlsx::Package::from_bytes(&bytes)
        .map_err(|error| Error::write(FileFormat::Xlsx, error))?;
    Ok(recorder.finish(package))
}

/// Converts an XLS workbook into an XLSB package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn xls_to_xlsb(
    source: &litchi_xls::Package,
    options: &Options,
) -> Result<Converted<litchi_xlsb::Package>> {
    let _ = (source, options);
    Err(Error::not_implemented(FileFormat::Xls, FileFormat::Xlsb))
}

/// Converts an XLSX package into an XLS workbook.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn xlsx_to_xls(
    source: &litchi_xlsx::Package,
    options: &Options,
) -> Result<Converted<litchi_xls::Package>> {
    let mut recorder = Recorder::new(options);
    let workbook = xlsx::read::read(source, &mut recorder)?;
    finish_xls(workbook, recorder)
}

/// Converts an XLSB package into an XLS workbook.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn xlsb_to_xls(
    source: &litchi_xlsb::Package,
    options: &Options,
) -> Result<Converted<litchi_xls::Package>> {
    let _ = (source, options);
    Err(Error::not_implemented(FileFormat::Xlsb, FileFormat::Xls))
}

/// Converts an XLSX package into an XLSB package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn xlsx_to_xlsb(
    source: &litchi_xlsx::Package,
    options: &Options,
) -> Result<Converted<litchi_xlsb::Package>> {
    let _ = (source, options);
    Err(Error::not_implemented(FileFormat::Xlsx, FileFormat::Xlsb))
}

/// Converts an XLSB package into an XLSX package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn xlsb_to_xlsx(
    source: &litchi_xlsb::Package,
    options: &Options,
) -> Result<Converted<litchi_xlsx::Package>> {
    let _ = (source, options);
    Err(Error::not_implemented(FileFormat::Xlsb, FileFormat::Xlsx))
}

/// Writes `workbook` as XLS and reopens it with `litchi-xls`.
fn finish_xls(workbook: model::Workbook, mut recorder: Recorder<'_>) -> Result<Converted<litchi_xls::Package>> {
    let bytes = xls::write::write(&workbook, &mut recorder)?;
    let package = litchi_xls::Package::from_bytes(&bytes)
        .map_err(|error| Error::write(FileFormat::Xls, error))?;
    Ok(recorder.finish(package))
}

/// Reads `input` as `source`, converts it and serializes it as `target`.
pub(crate) fn convert_bytes(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    match (source, target) {
        (FileFormat::Xls, FileFormat::Xlsx) => {
            let package = litchi_xls::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            xls_to_xlsx(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Xls, FileFormat::Xlsb) => {
            let package = litchi_xls::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            xls_to_xlsb(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Xlsx, FileFormat::Xls) => {
            let package = litchi_xlsx::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            xlsx_to_xls(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Xlsb, FileFormat::Xls) => {
            let package = litchi_xlsb::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            xlsb_to_xls(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Xlsx, FileFormat::Xlsb) => {
            let package = litchi_xlsx::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            xlsx_to_xlsb(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Xlsb, FileFormat::Xlsx) => {
            let package = litchi_xlsb::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            xlsb_to_xlsx(&package, options)?.try_map(|output| {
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
    fn xls_to_xlsb_is_not_implemented_yet() {
        let source = litchi_xls::Package::new().unwrap();
        assert_not_implemented(
            xls_to_xlsb(&source, &Options::new()),
            FileFormat::Xls,
            FileFormat::Xlsb,
        );
    }

    #[test]
    fn xlsb_to_xls_is_not_implemented_yet() {
        let source = litchi_xlsb::Package::new().unwrap();
        assert_not_implemented(
            xlsb_to_xls(&source, &Options::new()),
            FileFormat::Xlsb,
            FileFormat::Xls,
        );
    }

    #[test]
    fn xlsx_to_xlsb_is_not_implemented_yet() {
        let source = litchi_xlsx::Package::new().unwrap();
        assert_not_implemented(
            xlsx_to_xlsb(&source, &Options::new()),
            FileFormat::Xlsx,
            FileFormat::Xlsb,
        );
    }

    #[test]
    fn xlsb_to_xlsx_is_not_implemented_yet() {
        let source = litchi_xlsb::Package::new().unwrap();
        assert_not_implemented(
            xlsb_to_xlsx(&source, &Options::new()),
            FileFormat::Xlsb,
            FileFormat::Xlsx,
        );
    }
}
