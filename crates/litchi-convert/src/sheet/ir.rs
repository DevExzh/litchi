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

pub(super) struct Model {
    pub(super) external_links: Vec<Option<litchi_xls::writer::book::ExternalLink>>,
    pub(super) indexed_operands: Vec<(usize, String)>,
    objects: litchi_xlsx::authoring::ObjectParts,
    pub(super) workbook: Workbook,
    // SpreadsheetML ISO dates occupy string slots in the authoring model.
    #[cfg(feature = "ods")]
    iso_dates: std::collections::HashSet<u32>,
}

impl From<Workbook> for Model {
    fn from(workbook: Workbook) -> Self {
        Self {
            external_links: Vec::new(),
            indexed_operands: Vec::new(),
            objects: Default::default(),
            workbook,
            #[cfg(feature = "ods")]
            iso_dates: Default::default(),
        }
    }
}

/// Whether this build reads `format` into the workbook model.
pub(crate) const fn reads(format: FileFormat) -> bool {
    matches!(
        format,
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb
    )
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
    write(workbook, source, target, recorder)
}

/// Strict ODS exports use the ordinary serializer, restricted to plain
/// numeric cells. A cached result cannot verify a formula after Calc
/// recalculates it, and an Excel format is not a portable display string.
#[cfg(feature = "ods")]
#[cold]
fn check_display(book: &Workbook, source: FileFormat) -> Result<()> {
    use super::model::{Alignment, Color, Script, Underline, Value};
    use crate::Category;
    use litchi_sheet::formula::{Expr, Target};
    let refuse = |category| crate::route::unverified(source, FileFormat::Ods, category);
    let styles = &book.styles;
    if !styles.number_formats.is_empty()
        || styles
            .cell_xfs
            .iter()
            .chain(&styles.style_xfs)
            .any(|xf| xf.number_format != 0)
        || book
            .sheets
            .iter()
            .any(|sheet| !sheet.conditional_formats.is_empty())
    {
        return Err(refuse(Category::NumberFormats));
    }
    if styles.fonts.iter().any(|font| {
        font.name != "Calibri"
            || font.height != 220
            || font.bold
            || font.italic
            || font.strike
            || font.outline
            || font.shadow
            || font.underline != Underline::None
            || font.script != Script::Baseline
            || font.color != Color::Auto
    }) {
        return Err(refuse(Category::Fonts));
    }
    if styles
        .cell_xfs
        .iter()
        .any(|xf| xf.alignment != Alignment::default())
    {
        return Err(refuse(Category::CellStyles));
    }
    for sheet in &book.sheets {
        // The XLSX name still has its OOXML spelling. Decoding only the tab
        // would leave references and escaped literal underscores ambiguous.
        if source == FileFormat::Xlsx
            && sheet.name.as_bytes().windows(7).any(|word| {
                matches!(word, [b'_', b'x' | b'X', _, _, _, _, b'_'])
                    && word[2..6].iter().all(u8::is_ascii_hexdigit)
            })
        {
            return Err(refuse(Category::Other));
        }
        if sheet.default_column_width.is_some()
            || !sheet.columns.is_empty()
            || !sheet.rows.is_empty()
            || !sheet.merges.is_empty()
        {
            return Err(refuse(Category::Dimensions));
        }
        for cell in &sheet.cells {
            if cell.formula.is_some() {
                return Err(refuse(Category::Formulas));
            }
            // On the default grid, longer General values can be rounded
            // or printed in scientific notation in just one of the files.
            // Count the sign and decimal separator as well as the digits.
            match cell.value {
                Value::Blank => {},
                Value::Number(value) if value.is_finite() && value.to_string().len() <= 7 => {},
                Value::Number(_) => return Err(refuse(Category::Dimensions)),
                _ => return Err(refuse(Category::Cells)),
            }
        }
    }
    // A direct reference is emitted as a named range. Do not feed an
    // expression containing bracketed cell addresses to the name scanner.
    if book.names.iter().any(|name| {
        !matches!(name.formula.as_ref(), Some(Expr::Reference(reference))
            if matches!(reference.target, Target::Cell(_) | Target::Area(..)))
    }) {
        return Err(refuse(Category::DefinedNames));
    }
    Ok(())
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
        FileFormat::Xls => {
            let package = read_xls(input, recorder.options())?;
            #[cfg(feature = "ods")]
            if target == FileFormat::Ods {
                super::ods::source::xls(&package, recorder)?;
            }
            let input = xls::read::read(&package, target, recorder)?;
            Ok(Model {
                indexed_operands: input.indexed_operands,
                objects: input.objects,
                ..Model::from(input.workbook)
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
                let mut iso_dates = std::collections::HashSet::new();
                let workbook = xlsx::read::read_for_ods(&package, recorder, |id| {
                    iso_dates.insert(id);
                })?;
                super::ods::source::opc(&package.into_plain_opc(), source, &workbook, recorder)?;
                return Ok(Model {
                    external_links: Vec::new(),
                    indexed_operands: Vec::new(),
                    objects: Default::default(),
                    workbook,
                    iso_dates,
                });
            }
            xlsx::read::read(&package, target, recorder)
        },
        FileFormat::Xlsb => {
            let package = litchi_xlsb::Package::from_bytes_with_options(
                input,
                xlsb_open_options(recorder.options())?,
            )
            .map_err(|error| Error::read(source, error))?;
            let model = xlsb::read::read(&package, target, recorder)?;
            #[cfg(feature = "ods")]
            if target == FileFormat::Ods {
                super::ods::source::opc(package.opc_package(), source, &model.workbook, recorder)?;
            }
            Ok(model)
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
            let mut workbook = workbook;
            if source != FileFormat::Xlsx {
                // The binary readers have already projected their original
                // ordinals onto the emitted catalog, including any aliases.
                // XLSX uses the original table during its own read.
                let mut bindings = litchi_sheet::names::NameTable::default();
                for (i, name) in workbook.names.iter().enumerate() {
                    bindings.push_binding(name.binding(i));
                }
                super::names::check_consumers(
                    &mut workbook,
                    &bindings,
                    super::names::Target::OpenFormula,
                    &mut recorder,
                )?;
            }
            if options.on_loss == crate::OnLoss::Fail {
                check_display(&workbook, source)?;
            }
            let bytes = super::ods::write(&workbook, &model.iso_dates, &mut recorder)?;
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
        FileFormat::Xls => finish_xls(
            workbook,
            &model.indexed_operands,
            &model.external_links,
            recorder,
        )?
        .try_map(|output| {
            write_limited(
                options,
                |sink| output.write_to(sink),
                |error| Error::write(target, error),
            )
        }),
        FileFormat::Xlsb => {
            let package = xlsb::write::write(&workbook, &model.indexed_operands, &mut recorder)?;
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
