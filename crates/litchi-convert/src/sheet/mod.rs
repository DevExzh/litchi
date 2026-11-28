//! XLS <-> XLSX, XLS <-> XLSB and XLSX <-> XLSB conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod formula;
mod model;
mod names;
mod numfmt;
mod opc;
mod xls;
mod xlsb;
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
    finish_xlsx(workbook, recorder)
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
    let mut recorder = Recorder::new(options);
    let mut workbook = xls::read::read(source, &mut recorder)?;
    names::sanitize(&mut workbook, &mut recorder)?;
    let package = xlsb::write::write(&workbook, &mut recorder)?;
    Ok(recorder.finish(package))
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
    let mut recorder = Recorder::new(options);
    let workbook = xlsb::read::read(source, &mut recorder)?;
    finish_xls(workbook, recorder)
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
    let mut recorder = Recorder::new(options);
    let workbook = xlsx::read::read(source, &mut recorder)?;
    let package = xlsb::write::write(&workbook, &mut recorder)?;
    Ok(recorder.finish(package))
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
    let mut recorder = Recorder::new(options);
    let workbook = xlsb::read::read(source, &mut recorder)?;
    finish_xlsx(workbook, recorder)
}

/// Writes `workbook` as XLSX and reopens it with `litchi-xlsx`.
fn finish_xlsx(
    workbook: model::Workbook,
    mut recorder: Recorder<'_>,
) -> Result<Converted<litchi_xlsx::Package>> {
    let bytes = xlsx::write::write(&workbook, &mut recorder)?;
    let package = litchi_xlsx::Package::from_bytes(&bytes)
        .map_err(|error| Error::write(FileFormat::Xlsx, error))?;
    Ok(recorder.finish(package))
}

/// Writes `workbook` as XLS and reopens it with `litchi-xls`.
fn finish_xls(
    workbook: model::Workbook,
    mut recorder: Recorder<'_>,
) -> Result<Converted<litchi_xls::Package>> {
    let (bytes, features) = xls::write::write(&workbook, &mut recorder)?;
    let package = litchi_xls::Package::from_bytes(&bytes)
        .map_err(|error| Error::write(FileFormat::Xls, error))?;
    let package = xls::write::apply_features(package, &workbook, features, &mut recorder)?;
    Ok(recorder.finish(package))
}

/// Opens an XLS source, tolerating the defects Excel itself tolerates
/// (the converter re-encodes every record it keeps).
fn read_xls(input: &[u8]) -> Result<litchi_xls::Package> {
    litchi_xls::Package::from_bytes_with_options(
        input,
        litchi_xls::OpenOptions::new().leniency(litchi_xls::Leniency::TolerateAllDefects),
    )
    .map_err(|error| Error::read(FileFormat::Xls, error))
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
            let package = read_xls(input)?;
            xls_to_xlsx(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Xls, FileFormat::Xlsb) => {
            let package = read_xls(input)?;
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
