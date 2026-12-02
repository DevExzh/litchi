//! Tab-separated text projection of worksheet rows, moved verbatim from the
//! facade's `sheet::workbook::append_cell_text`, shared by the XLSX and XLSB
//! handles, and the bound every dense worksheet text projection is held to.
//!
//! The dense layout lays each worksheet out from A1 to its last used cell,
//! one line per row and a tab between cells, so its size follows the used
//! range rather than the cells stored. [`DenseTextBudget`] charges that size
//! before anything is read or allocated. [`SheetText`] applies the
//! [`SheetTextLayout`](litchi_core::text_output::SheetTextLayout) of the text
//! options, which writes a workbook whose used ranges do not fit one line
//! per non-empty cell instead.

use litchi_core::FileFormat;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
use litchi_core::sheet::{Cell as CoreCell, CellValue, Worksheet as CoreWorksheet};
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
use litchi_core::text_output::{SheetTextLayout, TextOutputOptions};

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
use crate::error::Result;
use crate::error::{Code, Error};

/// What reading worksheet text cell by cell instead takes.
const STORED_CELLS_SUGGESTION: &str = "read the stored cells through File::workbook and Worksheet::cells, or File::query, instead of the dense text";

/// The cells a workbook's dense text projection lays out, charged against
/// the [`TextOutputOptions`] cell limit, and the output-byte limit, which
/// every laid-out cell takes at least one byte of (its tab or its row's
/// newline).
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) struct DenseTextBudget {
    format: FileFormat,
    cells: u64,
    maximum: u64,
}

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
impl DenseTextBudget {
    pub(crate) fn new(format: FileFormat, options: TextOutputOptions<'_>) -> Self {
        Self {
            format,
            cells: 0,
            maximum: options.max_cells().min(options.max_output_bytes()),
        }
    }

    /// Charge one worksheet's `rows` by `columns` rectangle before any of it
    /// is read.
    pub(crate) fn charge(&mut self, sheet: &str, rows: usize, columns: usize) -> Result<()> {
        let cells = u64::try_from(rows)
            .unwrap_or(u64::MAX)
            .saturating_mul(u64::try_from(columns).unwrap_or(u64::MAX));
        let total = self.cells.saturating_add(cells);
        if total > self.maximum {
            return Err(dense_text_limit(
                self.format,
                sheet,
                rows,
                columns,
                total,
                self.maximum,
            ));
        }
        self.cells = total;
        Ok(())
    }
}

/// One workbook's cell text under the [`SheetTextLayout`] of its
/// [`TextOutputOptions`]: worksheets are pushed in workbook order and the
/// text is taken with [`SheetText::finish`].
///
/// A dense layout writes and charges each worksheet as it is pushed. An
/// automatic layout holds the pushed worksheets while their used ranges fit
/// the budget, so their stored cells are bounded by it, and writes them
/// densely at the end, or sparsely from the first worksheet that does not
/// fit.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) struct SheetText<S> {
    budget: DenseTextBudget,
    layout: SheetTextLayout,
    dense_cells: u64,
    stored_cells: u64,
    sparse: bool,
    held: Vec<S>,
    out: String,
}

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
impl<S> SheetText<S>
where
    S: CoreWorksheet,
    Error: From<S::Error>,
{
    pub(crate) fn new(format: FileFormat, options: TextOutputOptions<'_>) -> Self {
        let layout = options.sheet_layout();
        Self {
            budget: DenseTextBudget::new(format, options),
            layout,
            dense_cells: 0,
            stored_cells: 0,
            sparse: layout == SheetTextLayout::Sparse,
            held: Vec::new(),
            out: String::new(),
        }
    }

    /// Add the next worksheet of the workbook.
    pub(crate) fn push(&mut self, sheet: S) -> Result<()> {
        if self.layout == SheetTextLayout::Dense {
            return append_dense_sheet(&mut self.out, &mut self.budget, &sheet);
        }
        if self.sparse {
            return self.append_sparse(&sheet);
        }
        let rectangle = u64::try_from(sheet.row_count())
            .unwrap_or(u64::MAX)
            .saturating_mul(u64::try_from(sheet.column_count()).unwrap_or(u64::MAX));
        self.dense_cells = self.dense_cells.saturating_add(rectangle);
        if !self.layout.is_sparse(self.dense_cells, self.budget.maximum) {
            self.held.push(sheet);
            return Ok(());
        }
        self.sparse = true;
        for held in std::mem::take(&mut self.held) {
            self.append_sparse(&held)?;
        }
        self.append_sparse(&sheet)
    }

    /// The workbook's text.
    pub(crate) fn finish(mut self) -> Result<String> {
        for held in std::mem::take(&mut self.held) {
            append_dense_sheet(&mut self.out, &mut self.budget, &held)?;
        }
        Ok(self.out)
    }

    /// Append one worksheet in the sparse layout, charging its stored cells.
    fn append_sparse(&mut self, sheet: &S) -> Result<()> {
        let mut stored = Vec::new();
        for cell in sheet.cells() {
            let cell = cell?;
            let text = {
                let mut text = String::new();
                append_cell_text(&mut text, cell.value());
                text
            };
            stored.push((cell.row(), cell.column(), text));
        }
        self.stored_cells = self
            .stored_cells
            .saturating_add(u64::try_from(stored.len()).unwrap_or(u64::MAX));
        if self.stored_cells > self.budget.maximum {
            return Err(sparse_text_limit(
                self.budget.format,
                sheet.name(),
                self.stored_cells,
                self.budget.maximum,
            ));
        }
        stored.sort_by_key(|(row, column, _)| (*row, *column));
        for (row, column, text) in stored {
            if text.is_empty() {
                continue;
            }
            litchi_core::text_output::push_sparse_cell_reference(
                &mut self.out,
                sheet.name(),
                row,
                column,
            );
            self.out.push_str(&text);
            self.out.push('\n');
        }
        Ok(())
    }
}

/// The error for a workbook whose stored cells, once worksheet `sheet` is
/// reached, number `observed`, more than the `maximum` its sparse text
/// output is limited to.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
fn sparse_text_limit(format: FileFormat, sheet: &str, observed: u64, maximum: u64) -> Error {
    Error::new(
        Code::LimitExceeded,
        format!(
            "worksheet \"{sheet}\" is too large for sparse text output: the workbook stores {observed} cells, more than the {maximum} it is limited to"
        ),
    )
    .with_format(format)
    .with_suggestion(STORED_CELLS_SUGGESTION)
}

/// The error for a workbook whose dense text projection would lay out
/// `observed` cells, more than `maximum`, once worksheet `sheet` and its
/// `rows` by `columns` used range are reached.
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) fn dense_text_limit(
    format: FileFormat,
    sheet: &str,
    rows: usize,
    columns: usize,
    observed: u64,
    maximum: u64,
) -> Error {
    let range = match (rows, columns) {
        (0, _) | (_, 0) => "A1".to_owned(),
        (rows, columns) => format!(
            "A1:{}{rows}",
            column_letters(u32::try_from(columns - 1).unwrap_or(u32::MAX))
        ),
    };
    Error::new(
        Code::LimitExceeded,
        format!(
            "the used range {range} of worksheet \"{sheet}\" is too large for dense text output: the workbook's text would lay out {observed} cells, more than the {maximum} it is limited to"
        ),
    )
    .with_format(format)
    .with_suggestion(STORED_CELLS_SUGGESTION)
}

/// The dense-text limit error naming the first worksheet of `workbook` at
/// which its used ranges lay out more than `maximum` cells, for a format
/// whose own text projection reported only the totals. `None` when no
/// worksheet crosses `maximum`, so the format's own error stands.
#[cfg(feature = "xls")]
pub(crate) fn locate_dense_text_limit<W>(
    format: FileFormat,
    workbook: &W,
    maximum: u64,
) -> Option<Error>
where
    W: litchi_core::sheet::WorkbookTrait,
{
    use litchi_core::sheet::Worksheet as _;
    let mut total = 0_u64;
    for index in 0..workbook.worksheet_count() {
        let sheet = workbook.worksheet_by_index(index).ok()?;
        let (rows, columns) = (sheet.row_count(), sheet.column_count());
        total = total.saturating_add(
            u64::try_from(rows)
                .unwrap_or(u64::MAX)
                .saturating_mul(u64::try_from(columns).unwrap_or(u64::MAX)),
        );
        if total > maximum {
            return Some(dense_text_limit(
                format,
                sheet.name(),
                rows,
                columns,
                total,
                maximum,
            ));
        }
    }
    None
}

/// The error for worksheet text whose projection would take `observed`
/// bytes once worksheet `sheet` is reached, more than `maximum`.
#[cfg(feature = "ods")]
pub(crate) fn sheet_text_limit(
    format: FileFormat,
    sheet: &str,
    observed: u64,
    maximum: u64,
) -> Error {
    Error::new(
        Code::LimitExceeded,
        format!(
            "worksheet \"{sheet}\" is too large for text output: the workbook's text would take {observed} bytes, more than the {maximum} it is limited to"
        ),
    )
    .with_format(format)
    .with_suggestion(STORED_CELLS_SUGGESTION)
}

/// `A`, `B`, ..., `AA` for a zero-based column.
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
fn column_letters(mut column: u32) -> String {
    let mut letters = Vec::new();
    loop {
        letters.push(char::from(
            b'A' + u8::try_from(column % 26).unwrap_or_default(),
        ));
        if column < 26 {
            break;
        }
        column = column / 26 - 1;
    }
    letters.iter().rev().collect()
}

/// Append one worksheet's dense text: `row_count` lines of `column_count`
/// tab-separated cells, as [`CoreWorksheet::rows`] lays them out, built from
/// the stored cells alone after the budget admits the rectangle.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(super) fn append_dense_sheet<S>(
    out: &mut String,
    budget: &mut DenseTextBudget,
    sheet: &S,
) -> Result<()>
where
    S: CoreWorksheet,
    Error: From<S::Error>,
{
    let rows = sheet.row_count();
    let columns = sheet.column_count();
    budget.charge(sheet.name(), rows, columns)?;
    // Read the stored cells even for an empty rectangle: a worksheet that
    // fails to read reports no extent, and its error comes from its cells.
    let mut stored = Vec::new();
    for cell in sheet.cells() {
        stored.push(cell?);
    }
    let position = |cell: &S::Cell<'_>| (cell.row(), cell.column());
    if !stored.is_sorted_by_key(position) {
        stored.sort_by_key(position);
    }
    let mut next = stored.iter().peekable();
    for row in 1..=u32::try_from(rows).unwrap_or(u32::MAX) {
        for column in 1..=u32::try_from(columns).unwrap_or(u32::MAX) {
            if column > 1 {
                out.push('\t');
            }
            while next
                .next_if(|cell| position(cell) < (row, column))
                .is_some()
            {}
            if let Some(cell) = next.next_if(|cell| position(cell) == (row, column)) {
                append_cell_text(out, cell.value());
            }
        }
        out.push('\n');
    }
    Ok(())
}

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
fn append_cell_text(out: &mut String, cell: &CellValue) {
    match cell {
        CellValue::Empty => {},
        CellValue::Bool(value) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
        CellValue::Int(value) => out.push_str(&value.to_string()),
        CellValue::Float(value) => out.push_str(&value.to_string()),
        CellValue::String(value) => out.push_str(value),
        CellValue::DateTime(value) => out.push_str(&value.to_string()),
        CellValue::Error(value) => out.push_str(value),
        CellValue::Formula {
            formula,
            cached_value,
            ..
        } => match cached_value.as_deref() {
            Some(CellValue::String(value)) => out.push_str(value),
            Some(CellValue::Int(value)) => out.push_str(&value.to_string()),
            Some(CellValue::Float(value)) => out.push_str(&value.to_string()),
            Some(CellValue::Bool(value)) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
            _ => {
                out.push('=');
                out.push_str(formula);
            },
        },
    }
}
