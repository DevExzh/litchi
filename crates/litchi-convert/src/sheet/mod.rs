//! XLS <-> XLSX, XLS <-> XLSB and XLSX <-> XLSB conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod formula;
pub(crate) mod ir;
mod model;
mod names;
#[cfg(feature = "ods")]
mod ods;
pub(crate) mod upgrade;
mod xls;
mod xlsb;
mod xlsx;

use litchi_core::FileFormat;
use litchi_sheet::number_format::wire as numfmt;

use crate::convert::write_limited;
use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

fn opc_source_limits(
    options: &Options,
) -> std::result::Result<litchi_opc::SourceLimits, litchi_opc::OpcError> {
    let limits = &options.reopen_limits;
    litchi_opc::SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes)?
        .max_entry_bytes(limits.max_entry_bytes)?
        .max_aggregate_bytes(limits.max_aggregate_bytes)?
        .build()
}

fn bounded_usize(value: u64, format: FileFormat) -> Result<usize> {
    usize::try_from(value).map_err(|_| {
        Error::read(
            format,
            litchi_core::Error::from(std::io::Error::other(
                "reopen limit exceeds the platform addressable range",
            )),
        )
    })
}

fn xls_open_options(options: &Options) -> Result<litchi_xls::OpenOptions<'static>> {
    let limits = &options.reopen_limits;
    let source_limits = litchi_xls::SourceLimits::builder()
        .max_input_bytes(bounded_usize(limits.max_input_bytes, FileFormat::Xls)?)
        .map_err(|error| Error::read(FileFormat::Xls, error))?
        .max_entry_bytes(bounded_usize(limits.max_entry_bytes, FileFormat::Xls)?)
        .map_err(|error| Error::read(FileFormat::Xls, error))?
        .max_aggregate_bytes(bounded_usize(limits.max_aggregate_bytes, FileFormat::Xls)?)
        .map_err(|error| Error::read(FileFormat::Xls, error))?
        .build()
        .map_err(|error| Error::read(FileFormat::Xls, error))?;
    Ok(litchi_xls::OpenOptions::new()
        .source_limits(source_limits)
        .external_link_limits(options.xls_external_link_limits))
}

fn xlsx_open_options(options: &Options) -> Result<litchi_xlsx::OpenOptions> {
    let source_limits = opc_source_limits(options)
        .map_err(|error| Error::read(FileFormat::Xlsx, litchi_xlsx::Error::from(error)))?;
    Ok(litchi_xlsx::OpenOptions::new().source_limits(source_limits))
}

fn xlsb_open_options(options: &Options) -> Result<litchi_xlsb::OpenOptions> {
    let source_limits = opc_source_limits(options).map_err(|error| {
        Error::read(
            FileFormat::Xlsb,
            litchi_xlsb::package::error::Error::from(error),
        )
    })?;
    Ok(litchi_xlsb::OpenOptions::new().source_limits(source_limits))
}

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
    Ok(xls_xlsx_output(source, options)?.map(|(_, package)| package))
}

pub(crate) fn xls_to_xlsx_bytes(
    source: &litchi_xls::Package,
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    Ok(xls_xlsx_output(source, options)?.map(|(bytes, _)| bytes))
}

fn xls_xlsx_output(
    source: &litchi_xls::Package,
    options: &Options,
) -> Result<Converted<(Vec<u8>, litchi_xlsx::Package)>> {
    let mut recorder = Recorder::new(options);
    let input = xls::read::read(source, FileFormat::Xlsx, &mut recorder)?;
    let pivots = xls::pivots::read(source, &input.workbook, &mut recorder)?;
    write_and_open_xlsx(input.workbook, pivots, input.objects, recorder)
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
    let mut input = xls::read::read_with_drawings(source, FileFormat::Xlsb, &mut recorder, true)?;
    let styles = xls::binary_styles::Styles::prepare(&mut input.workbook, &mut recorder)?;
    let package = xlsb::write::write(
        &input.workbook,
        &input.storage,
        &input.indexed_operands,
        &input.objects,
        &mut recorder,
    )?;
    let hosts = xls::binary::hosts(input.drawing_hosts, input.workbook);
    if let Some(package) = styles.apply(package)
        && let Some(package) =
            xls::binary::attach(package, hosts, input.drawing_objects, &mut recorder)
    {
        return Ok(recorder.finish(package));
    }
    // An unpublishable style or drawing must not prevent conversion of the
    // original grid. Discard the entire attempted graph and its counters.
    let mut recorder = Recorder::new(options);
    let input = xls::read::read(source, FileFormat::Xlsb, &mut recorder)?;
    let package = xlsb::write::write(
        &input.workbook,
        &input.storage,
        &input.indexed_operands,
        &input.objects,
        &mut recorder,
    )?;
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
    let model = xlsx::read::read(source, FileFormat::Xls, &mut recorder)?;
    finish_xls(
        model.workbook,
        &model.indexed_operands,
        &model.external_links,
        &model.objects,
        recorder,
    )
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
    let model = xlsb::read::read(source, FileFormat::Xls, &mut recorder)?;
    finish_xls(
        model.workbook,
        &model.indexed_operands,
        &model.external_links,
        &model.objects,
        recorder,
    )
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
    let model = xlsx::read::read(source, FileFormat::Xlsb, &mut recorder)?;
    let package = xlsb::write::write_xlsx(
        &model.workbook,
        &model.storage,
        &model.objects,
        &mut recorder,
    )?;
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
    let model = xlsb::read::read(source, FileFormat::Xlsx, &mut recorder)?;
    finish_xlsx(
        model.workbook,
        litchi_xlsx::authoring::PivotParts::default(),
        model.objects,
        recorder,
    )
}

/// Writes `workbook` as XLSX and reopens it with `litchi-xlsx`.
fn finish_xlsx(
    workbook: model::Workbook,
    pivots: litchi_xlsx::authoring::PivotParts,
    objects: litchi_xlsx::authoring::ObjectParts,
    recorder: Recorder<'_>,
) -> Result<Converted<litchi_xlsx::Package>> {
    Ok(write_and_open_xlsx(workbook, pivots, objects, recorder)?.map(|(_, package)| package))
}

fn write_and_open_xlsx(
    workbook: model::Workbook,
    pivots: litchi_xlsx::authoring::PivotParts,
    objects: litchi_xlsx::authoring::ObjectParts,
    mut recorder: Recorder<'_>,
) -> Result<Converted<(Vec<u8>, litchi_xlsx::Package)>> {
    let bytes = xlsx::write::write(&workbook, pivots, objects, &mut recorder)?;
    let package = litchi_xlsx::Package::from_bytes_with_options(
        &bytes,
        xlsx_open_options(recorder.options())?,
    )
    .map_err(|error| Error::write(FileFormat::Xlsx, error))?;
    Ok(recorder.finish((bytes, package)))
}

/// Writes `workbook` as XLS and reopens it with `litchi-xls`.
fn finish_xls(
    workbook: model::Workbook,
    indexed_operands: &[(usize, String)],
    external_links: &[Option<litchi_xls::writer::book::ExternalLink>],
    objects: &litchi_xlsx::authoring::ObjectParts,
    mut recorder: Recorder<'_>,
) -> Result<Converted<litchi_xls::Package>> {
    let bytes = xls::write::write(
        workbook,
        indexed_operands,
        external_links,
        objects,
        &mut recorder,
    )?;
    let package = reopen_xls(&bytes, recorder.options())?;
    Ok(recorder.finish(package))
}

fn reopen_xls(bytes: &[u8], options: &Options) -> Result<litchi_xls::Package> {
    litchi_xls::Package::from_bytes_with_options(bytes, xls_open_options(options)?)
        .map_err(|error| Error::write(FileFormat::Xls, error))
}

fn finish_xls_bytes(model: ir::Model, mut recorder: Recorder<'_>) -> Result<Converted<Vec<u8>>> {
    let bytes = xls::write::write(
        model.workbook,
        &model.indexed_operands,
        &model.external_links,
        &model.objects,
        &mut recorder,
    )?;
    // Apply the caller's target reopen limits to the actual bounded output.
    // Return those same bytes after validation.
    reopen_xls(&bytes, recorder.options())?;
    Ok(recorder.finish(bytes))
}

pub(crate) fn xlsx_to_xls_bytes(
    source: &litchi_xlsx::Package,
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    let mut recorder = Recorder::new(options);
    let workbook = xlsx::read::read(source, FileFormat::Xls, &mut recorder)?;
    finish_xls_bytes(workbook, recorder)
}

/// Opens an XLS source, tolerating the defects Excel itself tolerates
/// (the converter re-encodes every record it keeps).
fn read_xls(input: &[u8], options: &Options) -> Result<litchi_xls::Package> {
    litchi_xls::Package::from_bytes_with_options(
        input,
        xls_open_options(options)?.leniency(litchi_xls::Leniency::TolerateAllDefects),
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
        (FileFormat::Xls, FileFormat::Xls) if options.upgrade_biff8 => {
            let upgraded = litchi_xls::upgrade::to_biff8(input, xls_open_options(options)?)
                .map_err(|error| Error::read(source, error))?;
            upgrade::finish(upgraded, options)
        },
        (FileFormat::Xls, FileFormat::Xlsx) => {
            let package = read_xls(input, options)?;
            xls_to_xlsx_bytes(&package, options)
        },
        (FileFormat::Xls, FileFormat::Xlsb) => {
            let package = read_xls(input, options)?;
            xls_to_xlsb(&package, options)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        (FileFormat::Xlsx, FileFormat::Xls) => {
            let mut recorder = Recorder::new(options);
            let workbook = {
                let package = litchi_xlsx::Package::from_bytes_with_options(
                    input,
                    xlsx_open_options(options)?,
                )
                .map_err(|error| Error::read(source, error))?;
                xlsx::read::read(&package, FileFormat::Xls, &mut recorder)?
            };
            finish_xls_bytes(workbook, recorder)
        },
        (FileFormat::Xlsb, FileFormat::Xls) => {
            let package =
                litchi_xlsb::Package::from_bytes_with_options(input, xlsb_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            xlsb_to_xls(&package, options)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        (FileFormat::Xlsx, FileFormat::Xlsb) => {
            let package =
                litchi_xlsx::Package::from_bytes_with_options(input, xlsx_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            xlsx_to_xlsb(&package, options)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        (FileFormat::Xlsb, FileFormat::Xlsx) => {
            let package =
                litchi_xlsb::Package::from_bytes_with_options(input, xlsb_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            xlsb_to_xlsx(&package, options)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        _ => Err(Error::Unsupported {
            from: source,
            to: target,
            reason: Unsupported::NotAPair,
        }),
    }
}
