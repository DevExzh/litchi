//! The workbook family view, [`WorkbookView`], with the generic
//! [`WorkbookTrait`] it implements by static dispatch.

use litchi_core::FileFormat;
use litchi_core::sheet::WorkbookTrait;
use litchi_core::{
    SequentialTextWriter, SheetTextLayout, TextObjectKind, TextOutputError, TextOutputOptions,
    TextOutputReport,
};
use std::io::Write;

use super::sheet::{Worksheet, Worksheets};

use crate::Result;
#[cfg(feature = "ods")]
use crate::format::ods::Ods;
#[cfg(feature = "xls")]
use crate::format::xls::Xls;
#[cfg(feature = "xlsb")]
use crate::format::xlsb::Xlsb;
#[cfg(feature = "xlsx")]
use crate::format::xlsx::Xlsx;

/// The workbook view of a [`File`](crate::File): the worksheets of XLS,
/// XLSX, XLSB, ODS and Numbers workbooks.
///
/// [`File::workbook`](crate::File::workbook) returns it. Its inherent reads
/// keep each format's behavior, including sheet-name matching: XLSX matches
/// names case-insensitively, the other formats exactly.
///
/// The view also implements [`WorkbookTrait`] by static dispatch to the
/// format handle, so a formula evaluator generic over the trait reads it
/// directly.
///
/// A Numbers sheet can hold several tables, each its own grid; the view
/// lends one worksheet per table. A sheet with one table is one worksheet
/// named after the sheet, a sheet with several tables is one worksheet per
/// table named `"{sheet}: {table}"`, and a sheet with no table is one empty
/// worksheet named after the sheet. The worksheet grid is the table's
/// declared extent, header rows included, with `A1` at its top-left cell.
///
/// ODS worksheets end at their last content cell: the padding runs of
/// empty, styled cells producers write are not cells of the worksheet.
///
/// ```no_run
/// use litchi_core::sheet::WorkbookTrait;
///
/// # fn main() -> litchi_ops::Result<()> {
/// let file = litchi_ops::open("budget.xlsx")?;
/// let workbook = file.workbook()?;
/// println!("{:?}", workbook.worksheet_names()?);
/// // The same view through the generic sheet trait.
/// let first = WorkbookTrait::worksheet_by_index(&workbook, 0);
/// # let _ = first;
/// # Ok(())
/// # }
/// ```
#[derive(Clone, Copy)]
pub struct WorkbookView<'a>(Inner<'a>);

#[derive(Clone, Copy)]
pub(crate) enum Inner<'a> {
    #[cfg(feature = "xlsx")]
    Xlsx(&'a Xlsx),
    #[cfg(feature = "xlsb")]
    Xlsb(&'a Xlsb),
    #[cfg(feature = "xls")]
    Xls(&'a Xls),
    #[cfg(feature = "ods")]
    Ods(&'a Ods),
    #[cfg(feature = "numbers")]
    Numbers {
        package: &'a litchi_numbers::Package,
        catalog: &'a super::sheet::numbers::Catalog,
    },
}

impl<'a> WorkbookView<'a> {
    #[cfg(feature = "markdown")]
    pub(crate) fn inner(&self) -> Inner<'a> {
        self.0
    }
    #[cfg(feature = "xlsx")]
    pub(crate) fn xlsx(handle: &'a Xlsx) -> Self {
        Self(Inner::Xlsx(handle))
    }

    #[cfg(feature = "xlsb")]
    pub(crate) fn xlsb(handle: &'a Xlsb) -> Self {
        Self(Inner::Xlsb(handle))
    }

    #[cfg(feature = "xls")]
    pub(crate) fn xls(handle: &'a Xls) -> Self {
        Self(Inner::Xls(handle))
    }

    #[cfg(feature = "ods")]
    pub(crate) fn ods(handle: &'a Ods) -> Self {
        Self(Inner::Ods(handle))
    }

    #[cfg(feature = "numbers")]
    pub(crate) fn numbers(
        package: &'a litchi_numbers::Package,
        catalog: &'a super::sheet::numbers::Catalog,
    ) -> Self {
        Self(Inner::Numbers { package, catalog })
    }

    /// The format of the workbook.
    #[must_use]
    pub fn format(&self) -> FileFormat {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(_) => FileFormat::Xlsx,
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(_) => FileFormat::Xlsb,
            #[cfg(feature = "xls")]
            Inner::Xls(_) => FileFormat::Xls,
            #[cfg(feature = "ods")]
            Inner::Ods(_) => FileFormat::Ods,
            #[cfg(feature = "numbers")]
            Inner::Numbers { .. } => FileFormat::Numbers,
        }
    }

    /// The worksheet names, in workbook order. XLSX lists every sheet kind;
    /// XLSB and XLS list worksheets only, as their readers do; Numbers lists
    /// the worksheets mapped from its tables, as [`WorkbookView`] describes.
    ///
    /// # Errors
    ///
    /// Returns [`Code::IoError`](crate::Code::IoError) when a source-backed
    /// workbook changed after open, and the format's typed error when its
    /// catalog cannot be read.
    pub fn worksheet_names(&self) -> Result<Vec<String>> {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(xlsx) => xlsx.worksheet_names(),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(xlsb) => xlsb.worksheet_names(),
            #[cfg(feature = "xls")]
            Inner::Xls(xls) => xls.worksheet_names(),
            #[cfg(feature = "ods")]
            Inner::Ods(ods) => Ok(ods
                .worksheets()?
                .iter()
                .map(|sheet| sheet.name.clone())
                .collect()),
            #[cfg(feature = "numbers")]
            Inner::Numbers { catalog, .. } => Ok(catalog.names().to_vec()),
        }
    }

    /// The number of worksheets, counted as [`Self::worksheet_names`] lists
    /// them.
    ///
    /// # Errors
    ///
    /// As [`Self::worksheet_names`].
    pub fn worksheet_count(&self) -> Result<usize> {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(xlsx) => xlsx.worksheet_count(),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(xlsb) => xlsb.worksheet_count(),
            #[cfg(feature = "xls")]
            Inner::Xls(xls) => xls.worksheet_count(),
            #[cfg(feature = "ods")]
            Inner::Ods(ods) => Ok(ods.worksheets()?.len()),
            #[cfg(feature = "numbers")]
            Inner::Numbers { catalog, .. } => Ok(catalog.names().len()),
        }
    }

    /// Lazily read worksheets in workbook order.
    ///
    /// The worksheet catalog iterator is borrowed from the underlying leaf
    /// handle. Worksheet payloads are decoded as each yielded worksheet is
    /// visited, and a per-worksheet error does not discard prior results.
    pub fn worksheets_iter(&'a self) -> Worksheets<'a> {
        WorkbookTrait::worksheets(self)
    }

    /// Stream worksheet rows to a caller-owned sink with bounded output.
    ///
    /// In the dense layout each worksheet row is one text object, cells
    /// joined with tabs; in the sparse layout each non-empty cell is one, as
    /// the [`SheetTextLayout`] of `options` selects. Worksheet boundaries use
    /// the paragraph separator policy.
    #[allow(irrefutable_let_patterns)]
    pub fn write_text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<crate::Error>> {
        #[cfg(feature = "numbers")]
        if let Inner::Numbers { package, .. } = self.0 {
            let mut writer = SequentialTextWriter::new(output, options);
            let mut failure = None;
            package.workbook_ref().for_each_plain_text_line(|line| {
                match writer.write_object(TextObjectKind::Paragraph, line) {
                    Ok(()) => true,
                    Err(error) => {
                        failure = Some(error);
                        false
                    },
                }
            });
            if let Some(error) = failure {
                return Err(error);
            }
            return Ok(writer.finish());
        }
        #[cfg(feature = "xls")]
        if let Inner::Xls(xls) = self.0 {
            return xls.write_text_to(output, options);
        }
        let mut writer = SequentialTextWriter::new(output, options);
        let layout = options.sheet_layout();
        let mut cells_seen = 0_u64;
        let mut dense_cells = 0_u64;
        let mut sparse = layout == SheetTextLayout::Sparse;
        // An automatic layout holds the worksheets read while their used
        // ranges fit, so their stored cells are within the budget.
        let mut held = Vec::new();
        for worksheet in self.worksheets_iter() {
            let worksheet = worksheet.map_err(|error| writer.document_error(error))?;
            if layout == SheetTextLayout::Dense {
                write_dense_rows(&mut writer, &worksheet, &mut cells_seen, options)?;
                continue;
            }
            if sparse {
                write_sparse_cells(&mut writer, &worksheet, &mut cells_seen, options)?;
                continue;
            }
            dense_cells = dense_cells.saturating_add(rectangle(&worksheet));
            if layout.is_sparse(dense_cells, options.max_cells()) {
                sparse = true;
                for held in held.drain(..) {
                    write_sparse_cells(&mut writer, &held, &mut cells_seen, options)?;
                }
                write_sparse_cells(&mut writer, &worksheet, &mut cells_seen, options)?;
            } else {
                held.push(worksheet);
            }
        }
        for worksheet in held {
            write_dense_rows(&mut writer, &worksheet, &mut cells_seen, options)?;
        }
        Ok(writer.finish())
    }
}

/// The cells of a worksheet's used-range rectangle.
fn rectangle(worksheet: &Worksheet<'_>) -> u64 {
    u64::try_from(litchi_core::sheet::Worksheet::row_count(worksheet))
        .unwrap_or(u64::MAX)
        .saturating_mul(
            u64::try_from(litchi_core::sheet::Worksheet::column_count(worksheet))
                .unwrap_or(u64::MAX),
        )
}

/// Write one worksheet densely: each row of its used range is one text
/// object, cells joined with tabs.
fn write_dense_rows<W: Write + ?Sized>(
    writer: &mut SequentialTextWriter<'_, '_, W>,
    worksheet: &Worksheet<'_>,
    cells_seen: &mut u64,
    options: TextOutputOptions<'_>,
) -> std::result::Result<(), TextOutputError<crate::Error>> {
    // Charge the whole dense rectangle before its first row is read.
    writer.check_cells::<crate::Error>(
        cells_seen.saturating_add(rectangle(worksheet)),
        options.max_cells(),
    )?;
    for row in litchi_core::sheet::Worksheet::rows(worksheet) {
        let row = row.map_err(|error| writer.document_error(error))?;
        let row_cells = u64::try_from(row.len()).unwrap_or(u64::MAX);
        *cells_seen = cells_seen.saturating_add(row_cells);
        writer.check_cells::<crate::Error>(*cells_seen, options.max_cells())?;
        let mut text = String::new();
        for (index, value) in row.iter().enumerate() {
            if index != 0 {
                text.push('\t');
            }
            append_cell_value(&mut text, value);
        }
        writer.write_object(TextObjectKind::Paragraph, &text)?;
    }
    Ok(())
}

/// Write one worksheet sparsely: each cell whose text is not empty is one
/// text object, its sheet-qualified reference, a tab and its text, as
/// [`SheetTextLayout::Sparse`] defines.
fn write_sparse_cells<W: Write + ?Sized>(
    writer: &mut SequentialTextWriter<'_, '_, W>,
    worksheet: &Worksheet<'_>,
    cells_seen: &mut u64,
    options: TextOutputOptions<'_>,
) -> std::result::Result<(), TextOutputError<crate::Error>> {
    use litchi_core::sheet::Cell as _;
    let mut stored = Vec::new();
    for cell in litchi_core::sheet::Worksheet::cells(worksheet) {
        let cell = cell.map_err(|error| writer.document_error(error))?;
        // Charge each stored cell before it is retained.
        *cells_seen = cells_seen.saturating_add(1);
        writer.check_cells::<crate::Error>(*cells_seen, options.max_cells())?;
        let mut text = String::new();
        append_cell_value(&mut text, cell.value());
        stored.push((cell.row(), cell.column(), text));
    }
    stored.sort_by_key(|(row, column, _)| (*row, *column));
    let name = litchi_core::sheet::Worksheet::name(worksheet);
    let mut line = String::new();
    for (row, column, text) in stored {
        if text.is_empty() {
            continue;
        }
        line.clear();
        litchi_core::text_output::push_sparse_cell_reference(&mut line, name, row, column);
        litchi_core::text_output::push_sparse_cell_text(&mut line, &text);
        writer.write_object(TextObjectKind::Paragraph, &line)?;
    }
    Ok(())
}

fn append_cell_value(text: &mut String, value: &litchi_core::sheet::CellValue) {
    use litchi_core::sheet::CellValue;
    match value {
        CellValue::Empty => {},
        CellValue::Bool(value) => text.push_str(if *value { "true" } else { "false" }),
        CellValue::Int(value) => text.push_str(&value.to_string()),
        CellValue::Float(value) | CellValue::DateTime(value) => text.push_str(&value.to_string()),
        CellValue::String(value) | CellValue::Error(value) => text.push_str(value),
        CellValue::Formula {
            formula,
            cached_value,
            ..
        } => {
            if let Some(cached_value) = cached_value.as_deref() {
                append_cell_value(text, cached_value);
            } else {
                text.push_str(formula);
            }
        },
    }
}

/// Static dispatch to the format handle's [`WorkbookTrait`]: XLSX and XLSB
/// as their handles implement it, XLS through its eager reader (read once
/// from the file on first use when the workbook was opened from a path),
/// ODS through its content index, and Numbers through its table mapping, as
/// [`WorkbookView`] describes.
impl WorkbookTrait for WorkbookView<'_> {
    type Error = crate::Error;
    type Worksheet<'b>
        = Worksheet<'b>
    where
        Self: 'b;
    type Worksheets<'b>
        = Worksheets<'b>
    where
        Self: 'b;

    fn active_sheet_index(&self) -> usize {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::active_sheet_index(handle),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::active_sheet_index(handle),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::active_sheet_index(handle),
            #[cfg(feature = "ods")]
            Inner::Ods(_) => 0,
            #[cfg(feature = "numbers")]
            Inner::Numbers { .. } => 0,
        }
    }

    fn active_worksheet(&self) -> Result<Worksheet<'_>> {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::active_worksheet(handle),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::active_worksheet(handle),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::active_worksheet(handle),
            #[cfg(feature = "ods")]
            Inner::Ods(handle) => super::sheet::ods::OdsSheet::at(handle, 0).map(Worksheet::ods),
            #[cfg(feature = "numbers")]
            Inner::Numbers { package, catalog } => {
                catalog.sheet(package, 0).map(Worksheet::numbers)
            },
        }
    }

    #[cfg(feature = "xls")]
    fn current_country_code(&self) -> Option<u16> {
        match self.0 {
            Inner::Xls(handle) => WorkbookTrait::current_country_code(handle),
            #[cfg(any(
                feature = "xlsx",
                feature = "xlsb",
                feature = "ods",
                feature = "numbers"
            ))]
            _ => None,
        }
    }

    fn is_1904_date_system(&self) -> bool {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::is_1904_date_system(handle),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::is_1904_date_system(handle),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::is_1904_date_system(handle),
            #[cfg(feature = "ods")]
            Inner::Ods(_) => false,
            #[cfg(feature = "numbers")]
            Inner::Numbers { .. } => false,
        }
    }

    fn worksheet_by_index(&self, index: usize) -> Result<Worksheet<'_>> {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::worksheet_by_index(handle, index),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::worksheet_by_index(handle, index),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::worksheet_by_index(handle, index),
            #[cfg(feature = "ods")]
            Inner::Ods(handle) => {
                super::sheet::ods::OdsSheet::at(handle, index).map(Worksheet::ods)
            },
            #[cfg(feature = "numbers")]
            Inner::Numbers { package, catalog } => {
                catalog.sheet(package, index).map(Worksheet::numbers)
            },
        }
    }

    fn worksheet_by_name(&self, name: &str) -> Result<Worksheet<'_>> {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::worksheet_by_name(handle, name),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::worksheet_by_name(handle, name),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::worksheet_by_name(handle, name),
            #[cfg(feature = "ods")]
            Inner::Ods(handle) => {
                super::sheet::ods::OdsSheet::named(handle, name).map(Worksheet::ods)
            },
            #[cfg(feature = "numbers")]
            Inner::Numbers { package, catalog } => {
                catalog.sheet_by_name(package, name).map(Worksheet::numbers)
            },
        }
    }

    fn worksheet_count(&self) -> usize {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::worksheet_count(handle),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::worksheet_count(handle),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::worksheet_count(handle),
            #[cfg(feature = "ods")]
            Inner::Ods(handle) => handle.trait_names().len(),
            #[cfg(feature = "numbers")]
            Inner::Numbers { catalog, .. } => catalog.names().len(),
        }
    }

    fn worksheet_names(&self) -> &[String] {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::worksheet_names(handle),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::worksheet_names(handle),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::worksheet_names(handle),
            #[cfg(feature = "ods")]
            Inner::Ods(handle) => handle.trait_names(),
            #[cfg(feature = "numbers")]
            Inner::Numbers { catalog, .. } => catalog.names(),
        }
    }

    fn worksheets(&self) -> Worksheets<'_> {
        match self.0 {
            #[cfg(feature = "xlsx")]
            Inner::Xlsx(handle) => WorkbookTrait::worksheets(handle),
            #[cfg(feature = "xlsb")]
            Inner::Xlsb(handle) => WorkbookTrait::worksheets(handle),
            #[cfg(feature = "xls")]
            Inner::Xls(handle) => WorkbookTrait::worksheets(handle),
            #[cfg(feature = "ods")]
            Inner::Ods(handle) => Worksheets::new(super::sheet::WorksheetsInner::Ods(
                super::sheet::ods::Worksheets::new(handle),
            )),
            #[cfg(feature = "numbers")]
            Inner::Numbers { package, catalog } => {
                Worksheets::new(super::sheet::WorksheetsInner::Numbers {
                    catalog,
                    package,
                    next: 0,
                })
            },
        }
    }
}

impl std::fmt::Debug for WorkbookView<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("WorkbookView")
            .field("format", &self.format())
            .finish_non_exhaustive()
    }
}
