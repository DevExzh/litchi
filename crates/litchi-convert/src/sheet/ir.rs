//! The spreadsheet family's route through its intermediate representation:
//! read any sheet format into the [`Workbook`](super::model::Workbook) and
//! write any sheet format out of it.
//!
//! The native pairs (see [`crate::route`]) keep their own converters, which
//! add pair-specific steps: XLS to XLSX carries pivot caches and tables,
//! XLS to XLSB renames defined names. This route has neither, and serves
//! every other pair of the family.

use litchi_core::FileFormat;

use super::model::Workbook;
use super::{
    finish_xls, finish_xlsx, read_xls, xls, xlsb, xlsb_open_options, xlsx, xlsx_open_options,
};
use crate::convert::write_limited;
use crate::error::{Error, Result};
use crate::options::Options;
use crate::report::{Converted, Recorder};

#[cfg(feature = "ods")]
mod equivalence;

struct Model {
    objects: litchi_xlsx::authoring::ObjectParts,
    workbook: Workbook,
    #[cfg(feature = "ods")]
    ods_details: super::ods::SourceDetails,
}

impl From<Workbook> for Model {
    fn from(workbook: Workbook) -> Self {
        Self {
            objects: Default::default(),
            workbook,
            #[cfg(feature = "ods")]
            ods_details: Default::default(),
        }
    }
}

/// Whether this build reads `format` into the workbook model.
pub(crate) const fn reads(format: FileFormat) -> bool {
    matches!(
        format,
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb
    ) || (cfg!(feature = "ods") && matches!(format, FileFormat::Ods))
}

/// Whether this build writes `format` out of the workbook model.
pub(crate) const fn writes(format: FileFormat) -> bool {
    matches!(
        format,
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb
    ) || (cfg!(feature = "ods") && matches!(format, FileFormat::Ods))
}

/// Converts `input` from `source` into `target` through the workbook model.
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
    #[cfg(feature = "ods")]
    if target == FileFormat::Ods {
        recorder.track_dropped_categories();
    }
    let workbook = read(source, target, input, &mut recorder)?;
    let result = write(workbook, source, target, recorder)?;
    #[cfg(feature = "ods")]
    if options.on_loss == crate::OnLoss::Fail
        && source == FileFormat::Ods
        && matches!(
            target,
            FileFormat::Xlsx | FileFormat::Xls | FileFormat::Xlsb
        )
    {
        crate::shared::odf::equivalence::verify(options, |rec| {
            equivalence::check(input, &result.output, target, rec)
        })?;
    }
    Ok(result)
}

/// Reads `input` as `source` into the workbook model, recording what the
/// model leaves out. `target` names the format the model is written as.
fn read(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    recorder: &mut Recorder<'_>,
) -> Result<Model> {
    match source {
        #[cfg(feature = "ods")]
        FileFormat::Ods => {
            let mut objects = Default::default();
            let workbook = super::ods::read::read_for_target(
                input,
                target,
                (target == FileFormat::Xlsx).then_some(&mut objects),
                recorder,
            )?;
            Ok(Model {
                workbook,
                objects,
                ods_details: Default::default(),
            })
        },
        FileFormat::Xls => {
            let package = read_xls(input, recorder.options())?;
            #[cfg(feature = "ods")]
            if target == FileFormat::Ods {
                super::ods::source::xls(&package, recorder)?;
            }
            let (workbook, objects) = xls::read::read(&package, target, recorder)?;
            Ok(Model {
                objects,
                ..Model::from(workbook)
            })
        },
        FileFormat::Xlsx => {
            let package = litchi_xlsx::Package::from_bytes_with_options(
                input,
                xlsx_open_options(recorder.options())?,
            )
            .map_err(|error| Error::read(source, error))?;
            #[cfg(feature = "ods")]
            if target == FileFormat::Ods {
                let mut ods_details = super::ods::SourceDetails::default();
                for sheet in package.workbook().sheets() {
                    if sheet.kind() == litchi_xlsx::WorksheetKind::Worksheet
                        && sheet
                            .defaults()
                            .map_err(|e| Error::read(source, e))?
                            .is_some_and(|d| d.hidden())
                    {
                        ods_details.hidden_rows.insert(sheet.position());
                    }
                }
                let workbook = xlsx::read::read_for_ods(&package, recorder, |id| {
                    ods_details.iso_dates.insert(id);
                })?;
                super::ods::source::opc(&package.into_plain_opc(), source, &workbook, recorder)?;
                return Ok(Model {
                    objects: Default::default(),
                    workbook,
                    ods_details,
                });
            }
            if target == FileFormat::Xlsb {
                return xlsx::read::read_for_binary(&package, recorder).map(Model::from);
            }
            xlsx::read::read(&package, recorder).map(Model::from)
        },
        FileFormat::Xlsb => {
            let package = litchi_xlsb::Package::from_bytes_with_options(
                input,
                xlsb_open_options(recorder.options())?,
            )
            .map_err(|error| Error::read(source, error))?;
            let workbook = xlsb::read::read(&package, target, recorder)?;
            #[cfg(feature = "ods")]
            if target == FileFormat::Ods {
                let policy = package
                    .workbook()
                    .map_err(|e| Error::read(source, e))?
                    .calc();
                if policy.mode() != litchi_xlsb::calc::Mode::Auto
                    || policy.has(litchi_xlsb::calc::Opts::ITERATE)
                    || !policy.has(litchi_xlsb::calc::Opts::FULL_PRECISION)
                {
                    recorder.degraded(
                        crate::Category::Calculation,
                        crate::Location::Document,
                        crate::Reason::NotRepresentable,
                    )?;
                }
                super::ods::source::opc(package.opc_package(), source, &workbook, recorder)?;
            }
            Ok(Model::from(workbook))
        },
        _ => Err(Error::not_implemented(source, target)),
    }
}

/// Writes `workbook` as `target`, reopens the result with the target's leaf
/// crate, and serializes it under the output ceiling.
fn write(
    model: Model,
    source: FileFormat,
    target: FileFormat,
    mut recorder: Recorder<'_>,
) -> Result<Converted<Vec<u8>>> {
    let workbook = model.workbook;
    let options = recorder.options();
    match target {
        #[cfg(feature = "ods")]
        FileFormat::Ods => {
            let bytes = super::ods::write(&workbook, &model.ods_details, &mut recorder)?;
            Ok(recorder.finish(bytes))
        },
        FileFormat::Xlsx => {
            let pivots = litchi_xlsx::authoring::PivotParts::default();
            finish_xlsx(workbook, pivots, model.objects, recorder)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        FileFormat::Xls => finish_xls(workbook, recorder)?.try_map(|output| {
            write_limited(
                options,
                |sink| output.write_to(sink),
                |error| Error::write(target, error),
            )
        }),
        FileFormat::Xlsb => {
            let package = xlsb::write::write(&workbook, source, &mut recorder)?;
            recorder.finish(package).try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        _ => Err(Error::not_implemented(source, target)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fixture(name: &str) -> Vec<u8> {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/excel")
            .join(name);
        std::fs::read(&path).unwrap_or_else(|error| panic!("{}: {error}", path.display()))
    }

    /// A native pair without pair-specific steps produces the same bytes
    /// and the same report through the workbook model.
    #[test]
    fn the_model_route_matches_the_native_pairs_it_shadows() {
        let pairs = [
            (FileFormat::Xlsx, FileFormat::Xls, "xlsx"),
            (FileFormat::Xlsb, FileFormat::Xls, "xlsb"),
            (FileFormat::Xlsx, FileFormat::Xlsb, "xlsx"),
            (FileFormat::Xlsb, FileFormat::Xlsx, "xlsb"),
        ];
        for (source, target, extension) in pairs {
            let input = fixture(&format!("excel-values-formulas-chart.{extension}"));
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

    /// The identity route reads and writes one format through the model.
    #[test]
    fn identity_routes_reopen() {
        for (format, extension) in [
            (FileFormat::Xls, "xls"),
            (FileFormat::Xlsx, "xlsx"),
            (FileFormat::Xlsb, "xlsb"),
        ] {
            let input = fixture(&format!("excel-values-formulas-chart.{extension}"));
            let routed = convert(format, format, &input, &Options::new()).unwrap();
            assert_eq!(
                crate::detect::detect(&routed.output),
                Some(format),
                "{format:?}"
            );
        }
    }

    #[cfg(not(feature = "ods"))]
    #[test]
    fn a_format_without_an_adapter_is_refused_before_reading() {
        for (source, target) in [
            (FileFormat::Ods, FileFormat::Xlsx),
            (FileFormat::Ods, FileFormat::Xlsb),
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
