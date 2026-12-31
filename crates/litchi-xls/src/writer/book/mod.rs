//! A from-scratch BIFF8 workbook writer over a typed workbook description.
//!
//! [`crate::writer::book::write`] serializes a [`crate::writer::book::Book`] record by record ([MS-XLS] 2.1.7): the
//! globals substream (fonts, number formats, cell and style formats, named
//! styles, palette, sheets, supporting links, defined names, shared strings)
//! and one worksheet substream per sheet with rows, cells, formulas with
//! cached values (array formulas included), outline levels, merges, panes,
//! page setup and protection. Notes, hyperlinks, data validations,
//! conditional formats and the auto filter are then added through the
//! sheet-feature edit of the written package.
//!
//! Formulas are [`litchi_sheet::formula::Expr`] trees, encoded with
//! [`crate::formula_expr::encode`]: 3-D references register EXTERNSHEET
//! entries and supporting books, defined names (global, sheet-scoped and
//! built-in) become `PtgName`/`PtgNameX` operands, and functions newer than
//! BIFF8 are called through hidden `_xlfn.` NAME records.
//!
//! Content beyond the BIFF8 limits is shortened or left out, and each such
//! decision is returned as a [`crate::writer::book::Finding`], so the written file always stays
//! valid.

mod external;
mod model;
mod sst;
pub use external::ExternalLink;

use std::borrow::{Borrow, Cow};
use std::collections::HashMap;

use litchi_core::RGBColor;
use litchi_sheet::formula::{ErrorValue, Expr, Function, NameRef, SheetScope, functions};
use litchi_sheet::print::PageNumber;

use crate::Package;
use crate::formula_expr::{self, EncodeContext, EncodeError, Encoded, Kind, NameToken, Root};
use crate::sheet_features::Area;
use crate::sheet_features::edit as feature;

pub use model::{
    Alignment, Book, Border, Cell, CellStyle, CellStyleKind, Color, ColumnInfo, CompareOp,
    ConditionalFormat, DefinedName, ErrorStyle, ExternalBook, Fill, Font, FormatRule, FormatStyle,
    Formula, FormulaKind, HAlign, Hyperlink, IconThreshold, Line, LineStyle, Margins, NameScope,
    Note, Orientation, PageSetup, Pane, Pattern, Range, ReadingOrder, RichText, RowInfo, Run,
    Script, Sheet, SheetProtection, SheetView, Styles, Underline, VAlign, Validation,
    ValidationKind, Value, Visibility, WorkbookProtection, Xf,
};

/// The last BIFF8 row.
pub const MAX_ROW: u32 = 65_535;
/// The last BIFF8 column.
pub const MAX_COLUMN: u32 = 255;
/// The most characters a cell's text holds.
pub const MAX_CELL_TEXT: usize = 32_767;
/// The most cell and style formats Excel 97-2003 keeps.
pub const MAX_XFS: usize = 4_050;
/// The most fonts.
pub const MAX_FONTS: usize = 510;
/// The most custom number formats.
pub const MAX_NUMBER_FORMATS: usize = 200;
/// The most characters of a sheet name.
pub const MAX_SHEET_NAME: usize = 31;
/// The largest record payload.
const MAX_RECORD: usize = 8_224;

/// A BIFF8 ceiling the workbook exceeded.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Limit {
    /// A sheet name is longer than 31 characters.
    SheetNameLength,
    /// There are more than 4,050 cell and style formats.
    CellFormats,
    /// There are more than 510 fonts.
    Fonts,
    /// There are more than 200 custom number formats.
    NumberFormats,
    /// A row is beyond row 65,536.
    Rows,
    /// A column is beyond column IV (256).
    Columns,
    /// A text value is longer than 32,767 characters.
    CellTextLength,
}

/// Where a finding applies.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Location {
    /// The workbook as a whole.
    Workbook,
    /// One sheet.
    Sheet(usize),
    /// One cell.
    Cell {
        /// Sheet index.
        sheet: usize,
        /// Row.
        row: u32,
        /// Column.
        column: u32,
    },
    /// One column span, by its first column.
    Column {
        /// Sheet index.
        sheet: usize,
        /// First column.
        column: u32,
    },
    /// One defined name, by index into [`Book::names`].
    DefinedName(usize),
}

/// The kind of content a finding is about.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Item {
    /// Cells.
    Cells,
    /// A column span.
    Column,
    /// Merged ranges.
    Merges,
    /// A data validation.
    Validation,
    /// A conditional format.
    ConditionalFormat,
    /// A note.
    Note,
    /// A hyperlink.
    Hyperlink,
    /// The auto filter.
    AutoFilter,
    /// Every note, hyperlink, validation, conditional format and filter of
    /// the workbook.
    SheetFeatures,
}

/// A writer decision about content BIFF8 cannot hold as given.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Finding {
    /// Content exceeding a ceiling was shortened and the rest kept.
    Shortened {
        /// The ceiling.
        limit: Limit,
        /// Where.
        location: Location,
        /// The value the workbook needs.
        value: u64,
        /// The BIFF8 maximum.
        maximum: u64,
    },
    /// Content exceeding a ceiling was left out.
    LimitDropped {
        /// What was left out.
        item: Item,
        /// The ceiling.
        limit: Limit,
        /// Where.
        location: Location,
        /// The value the workbook needs.
        value: u64,
        /// The BIFF8 maximum.
        maximum: u64,
    },
    /// A cell formula has no BIFF8 encoding; the cell keeps its cached value.
    FormulaNotEncoded {
        /// The cell.
        location: Location,
        /// Why.
        error: EncodeError,
    },
    /// A defined name's formula has no BIFF8 encoding; it refers to `#REF!`.
    NameNotEncoded {
        /// Index into [`Book::names`].
        index: usize,
        /// Why.
        error: EncodeError,
    },
    /// A validation or conditional format was left out because one of its
    /// formulas has no BIFF8 encoding.
    FeatureFormulaNotEncoded {
        /// What was left out.
        item: Item,
        /// The sheet.
        sheet: usize,
    },
    /// The sheet-feature edit refused an item, which was left out.
    Refused {
        /// What was left out.
        item: Item,
        /// Where.
        location: Location,
    },
    /// A colour was written as the nearest palette entry.
    PaletteApproximated,
    /// The document properties could not be written.
    PropertiesNotWritten,
}

/// How much of each kind of content was written.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct Summary {
    /// Cells inside the BIFF8 grid.
    pub cells: u64,
    /// Formula records (array members included).
    pub formulas: u64,
    /// Merged ranges.
    pub merges: u64,
    /// Notes.
    pub notes: u64,
    /// Hyperlinks.
    pub hyperlinks: u64,
    /// Data validations.
    pub validations: u64,
    /// Conditional formats.
    pub conditional_formats: u64,
}

/// Why a workbook could not be written.
#[derive(Debug)]
pub enum WriteError {
    /// The compound file could not be assembled.
    Container(litchi_cfb::OleError),
    /// The written workbook could not be reopened.
    Reopen(crate::package::Error),
    /// The sheet-feature edit refused the written workbook.
    SheetFeatures(feature::Error),
}

impl std::fmt::Display for WriteError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Container(error) => write!(f, "the compound file could not be written: {error}"),
            Self::Reopen(error) => write!(f, "the written workbook does not reopen: {error}"),
            Self::SheetFeatures(error) => {
                write!(f, "the sheet features could not be added: {error}")
            },
        }
    }
}

impl std::error::Error for WriteError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Container(error) => Some(error),
            Self::Reopen(error) => Some(error),
            Self::SheetFeatures(error) => Some(error),
        }
    }
}

/// A written workbook with what the writer had to change.
#[derive(Debug)]
pub struct Written {
    /// The written package.
    pub package: Package,
    /// The writer's decisions, in the order it made them.
    pub findings: Vec<Finding>,
    /// What was written.
    pub summary: Summary,
}

/// Writes `book` as a new XLS package.
///
/// # Errors
///
/// Returns an error when the compound file cannot be assembled or the
/// written workbook cannot be reopened; content beyond the BIFF8 limits is
/// reported as [`crate::writer::book::Finding`]s instead.
pub fn write(book: &Book) -> Result<Written, WriteError> {
    write_with_options(book, crate::OpenOptions::default())
}

/// [`write`], reopening the written workbook under `options`.
pub(crate) fn write_with_options(
    book: &Book,
    options: crate::OpenOptions<'_>,
) -> Result<Written, WriteError> {
    write_with_property_streams(book, options, None)
}

/// Writes the original OLE property sets verbatim when upgrading a workbook.
pub(crate) fn write_with_property_streams(
    book: &Book,
    options: crate::OpenOptions<'_>,
    property_streams_override: Option<Vec<(&'static str, Vec<u8>)>>,
) -> Result<Written, WriteError> {
    publish(
        Writer::new(book, None, &[]),
        options,
        property_streams_override,
        &mut Vec::new(),
    )
}

/// Write SpreadsheetML operands, retaining any explicitly selected binary
/// name ordinals. Each pair binds a reserved formula spelling to a zero-based
/// declaration in `book.names`.
pub fn write_projected(
    book: &Book,
    indexed_operands: &[(usize, String)],
    links: &[Option<ExternalLink>],
) -> Result<Written, WriteError> {
    write_projected_with_rule_indices(book, indexed_operands, links).map(|(written, _)| written)
}

/// Like [`write_projected`], also returning the zero-based input rule index
/// for each [`Finding::FeatureFormulaNotEncoded`], in finding order.
/// Validation and conditional-format positions are counted separately per sheet.
pub fn write_projected_with_rule_indices(
    book: &Book,
    indexed_operands: &[(usize, String)],
    links: &[Option<ExternalLink>],
) -> Result<(Written, Vec<usize>), WriteError> {
    write_projected_with_settings(
        book,
        indexed_operands,
        links,
        crate::CalculationMode::Automatic,
        &|_| None,
    )
}

/// Like [`write_projected_with_rule_indices`], with a common calculation mode
/// for all worksheets and an optional starting page number per zero-based sheet.
pub fn write_projected_with_settings(
    book: &Book,
    indexed_operands: &[(usize, String)],
    links: &[Option<ExternalLink>],
    calculation_mode: crate::CalculationMode,
    first_page: &dyn Fn(usize) -> Option<PageNumber>,
) -> Result<(Written, Vec<usize>), WriteError> {
    write_projected_with_shown_notes(
        book,
        indexed_operands,
        links,
        calculation_mode,
        first_page,
        &|_, _| false,
    )
}

/// Like [`write_projected_with_settings`]; `shown_note` tells for a sheet and
/// a position in [`Sheet::notes`] whether the box of that note is always
/// shown.
pub fn write_projected_with_shown_notes(
    book: &Book,
    indexed_operands: &[(usize, String)],
    links: &[Option<ExternalLink>],
    calculation_mode: crate::CalculationMode,
    first_page: &dyn Fn(usize) -> Option<PageNumber>,
    shown_note: &dyn Fn(usize, usize) -> bool,
) -> Result<(Written, Vec<usize>), WriteError> {
    write_projected_with_calculation(
        book,
        indexed_operands,
        links,
        calculation_mode,
        false,
        first_page,
        shown_note,
    )
}

/// As [`write_projected_with_shown_notes`], preserving a request for
/// recalculation on load in every worksheet's UNCALCED record.
pub fn write_projected_with_calculation(
    book: &Book,
    indexed_operands: &[(usize, String)],
    links: &[Option<ExternalLink>],
    calculation_mode: crate::CalculationMode,
    pending: bool,
    first_page: &dyn Fn(usize) -> Option<PageNumber>,
    shown_note: &dyn Fn(usize, usize) -> bool,
) -> Result<(Written, Vec<usize>), WriteError> {
    let mut indices = Vec::new();
    let mut writer = Writer::new(book, Some(indexed_operands), links);
    writer.first_page = first_page;
    writer.shown_note = shown_note;
    writer.calculation_mode = calculation_mode;
    writer.pending = pending;
    let written = publish(writer, crate::OpenOptions::default(), None, &mut indices)?;
    Ok((written, indices))
}

fn publish(
    writer: Writer<'_>,
    options: crate::OpenOptions<'_>,
    property_streams_override: Option<Vec<(&'static str, Vec<u8>)>>,
    indices: &mut Vec<usize>,
) -> Result<Written, WriteError> {
    let book = writer.book;
    prepare(writer, property_streams_override, indices)?.finish(book, options)
}

/// An internal BIFF8 image takes ownership of its legacy input. Once the
/// stream is encoded, only the sheet features are needed for publication.
/// Release the cell arrays before the container write and validation open.
pub(crate) fn write_lowered(
    mut book: Book,
    options: crate::OpenOptions<'_>,
) -> Result<Written, WriteError> {
    let prepared = prepare(Writer::new(&book, None, &[]), None, &mut Vec::new())?;
    for sheet in &mut book.sheets {
        sheet.cells = Vec::new();
    }
    prepared.finish(&book, options)
}

struct Prepared {
    ole: litchi_cfb::writer::OleWriter,
    features: Vec<SheetFeatures>,
    findings: Vec<Finding>,
    summary: Summary,
}

fn prepare(
    mut writer: Writer<'_>,
    property_streams_override: Option<Vec<(&'static str, Vec<u8>)>>,
    indices: &mut Vec<usize>,
) -> Result<Prepared, WriteError> {
    let book = writer.book;
    let features = writer.features(indices);
    let stream = writer.workbook_stream();
    let mut ole = litchi_cfb::writer::OleWriter::new();
    ole.create_stream_owned(&["Workbook"], stream)
        .map_err(WriteError::Container)?;
    if let Some(streams) = property_streams_override {
        for (name, bytes) in streams {
            ole.create_stream_owned(&[name], bytes)
                .map_err(WriteError::Container)?;
        }
    } else {
        let properties =
            litchi_ole_common::property_set::summary_properties::SummaryProperties::from_metadata(
                &book.properties,
            );
        if let Some(streams) = property_streams(properties.ok().as_ref(), &mut writer.findings) {
            streams
                .write_into(&mut ole)
                .map_err(WriteError::Container)?;
        }
    }
    Ok(Prepared {
        ole,
        features,
        findings: writer.findings,
        summary: writer.summary,
    })
}

/// The property-set streams of `properties`, or `None` when there is
/// nothing to write. Properties that cannot be represented (`None`) or whose
/// streams would not be written as given are left out and recorded as
/// [`Finding::PropertiesNotWritten`], never dropped silently.
fn property_streams(
    properties: Option<&litchi_ole_common::property_set::SummaryProperties>,
    findings: &mut Vec<Finding>,
) -> Option<litchi_ole_common::property_set::summary_properties::Streams> {
    match properties.map(litchi_ole_common::property_set::SummaryProperties::to_streams) {
        Some(Ok(streams)) => streams,
        None | Some(Err(_)) => {
            findings.push(Finding::PropertiesNotWritten);
            None
        },
    }
}

/// The encoded validations and conditional formats of one sheet.
#[derive(Default)]
struct SheetFeatures {
    validations: Vec<feature::Validation>,
    formats: Vec<feature::Format>,
    /// Whether the box of each note is always shown.
    shown_notes: Vec<bool>,
}

fn area(range: &Range) -> Area {
    Area {
        first_row: u16_of(range.first_row.min(MAX_ROW) as usize),
        last_row: u16_of(range.last_row.min(MAX_ROW) as usize),
        first_column: u16_of(range.first_column.min(MAX_COLUMN) as usize),
        last_column: u16_of(range.last_column.min(MAX_COLUMN) as usize),
    }
}

/// Appends BIFF8 records.
#[derive(Default)]
struct Records {
    data: Vec<u8>,
}

impl Records {
    /// One record; a payload above the record limit continues in CONTINUE
    /// records.
    fn push(&mut self, kind: u16, payload: &[u8]) {
        let (first, mut rest) = payload.split_at(payload.len().min(MAX_RECORD));
        self.header(kind, first.len());
        self.data.extend_from_slice(first);
        while !rest.is_empty() {
            let (chunk, tail) = rest.split_at(rest.len().min(MAX_RECORD));
            self.header(0x003C, chunk.len());
            self.data.extend_from_slice(chunk);
            rest = tail;
        }
    }

    fn header(&mut self, kind: u16, length: usize) {
        self.data.extend_from_slice(&kind.to_le_bytes());
        self.data
            .extend_from_slice(&u16::try_from(length).unwrap_or(u16::MAX).to_le_bytes());
    }
}

fn u16_of(value: usize) -> u16 {
    u16::try_from(value).unwrap_or(u16::MAX)
}

/// Writes UTF-16 units compressed (one byte each) when every unit fits,
/// with the flag byte first.
fn push_chars(out: &mut Vec<u8>, units: &[u16]) {
    if units.iter().all(|unit| *unit <= 0xFF) {
        out.push(0);
        out.extend(units.iter().map(|unit| u8::try_from(*unit).unwrap_or(b'?')));
    } else {
        out.push(1);
        for unit in units {
            out.extend_from_slice(&unit.to_le_bytes());
        }
    }
}

/// An `XLUnicodeString`: 16-bit count, flags, characters.
fn unicode_string(out: &mut Vec<u8>, text: &str) {
    let units: Vec<u16> = text.encode_utf16().collect();
    out.extend_from_slice(&u16_of(units.len()).to_le_bytes());
    push_chars(out, &units);
}

/// A `ShortXLUnicodeString`: 8-bit count, flags, characters.
fn short_string(out: &mut Vec<u8>, text: &str) {
    let units: Vec<u16> = text.encode_utf16().take(255).collect();
    out.push(u8::try_from(units.len()).unwrap_or(255));
    push_chars(out, &units);
}

/// One supporting book of the writer.
#[derive(Debug, Clone, PartialEq)]
enum SupBook {
    Internal,
    External {
        book: u32,
        sheets: Vec<String>,
        names: litchi_sheet::names::NameTable,
    },
    AddIn {
        names: litchi_sheet::names::NameTable,
    },
}

/// The workbook-wide link tables formulas are encoded against.
struct Links<'a> {
    prepared: &'a [Option<ExternalLink>],
    book: &'a Book,
    books: Vec<SupBook>,
    xti: Vec<(u16, i16, i16)>,
    /// NAME records: the book's names first, then `_xlfn.` function names.
    names: Vec<NameRecord>,
    bindings: litchi_sheet::names::NameTable,
    syntax: litchi_sheet::names::NameSyntax,
    /// The sheet whose formula is being encoded.
    current_sheet: Option<usize>,
    // Collect the exact resolved ordinals while encoding each NAME once.
    dependencies: Option<Vec<usize>>,
    unavailable: std::collections::HashSet<usize>,
}

struct NameRecord {
    name: String,
    builtin: Option<u8>,
    scope: Option<usize>,
    hidden: bool,
    function: bool,
    tokens: Encoded,
}

impl Links<'_> {
    fn book_index(&mut self, book: SupBook) -> u16 {
        let position = self.books.iter().position(|held| match (held, &book) {
            (SupBook::External { book: a, .. }, SupBook::External { book: b, .. }) => a == b,
            (SupBook::AddIn { .. }, SupBook::AddIn { .. })
            | (SupBook::Internal, SupBook::Internal) => true,
            _ => false,
        });
        u16_of(position.unwrap_or_else(|| {
            self.books.push(book);
            self.books.len() - 1
        }))
    }

    fn xti(&mut self, entry: (u16, i16, i16)) -> u16 {
        u16_of(
            self.xti
                .iter()
                .position(|held| *held == entry)
                .unwrap_or_else(|| {
                    self.xti.push(entry);
                    self.xti.len() - 1
                }),
        )
    }

    fn sheet(&self, name: &str) -> Option<i16> {
        self.book
            .sheet_index(name)
            .and_then(|index| i16::try_from(index).ok())
    }

    fn external_sheet(&mut self, book: u16, sheet: &str) -> i16 {
        let Some(SupBook::External { sheets, .. }) = self.books.get_mut(usize::from(book)) else {
            return -2;
        };
        let index = sheets
            .iter()
            .position(|held| crate::sheet_name::equivalent(held, sheet))
            .unwrap_or_else(|| {
                sheets.push(sheet.to_owned());
                sheets.len() - 1
            });
        i16::try_from(index).unwrap_or(-2)
    }

    fn external_book(&mut self, book: u32) -> Option<u16> {
        let external = self
            .book
            .external_books
            .get(usize::try_from(book).ok()?.checked_sub(1)?)?;
        Some(self.book_index(SupBook::External {
            book,
            sheets: external.sheets.clone(),
            names: litchi_sheet::names::NameTable::biff_catalog(
                external.names.iter().enumerate().map(|(i, n)| {
                    litchi_sheet::names::NameBinding::new(
                        i,
                        litchi_sheet::names::NameScope::Workbook,
                        None,
                        n.clone(),
                    )
                }),
            ),
        }))
    }

    fn add_in(&mut self, name: &str) -> Option<NameToken> {
        let book = self.book_index(SupBook::AddIn {
            names: Default::default(),
        });
        let Some(SupBook::AddIn { names }) = self.books.get_mut(usize::from(book)) else {
            return None;
        };
        let index = names.intern_user(name)?;
        let ixti = self.xti((book, -2, -2));
        Some(NameToken::NameX(ixti, u16_of(index + 1)))
    }
}

impl EncodeContext for Links<'_> {
    fn ixti(&mut self, scope: &SheetScope) -> Option<u16> {
        match scope {
            SheetScope::Local => None,
            SheetScope::Sheet(name) => {
                let sheet = self.sheet(name)?;
                let internal = self.book_index(SupBook::Internal);
                Some(self.xti((internal, sheet, sheet)))
            },
            SheetScope::Span(first, last) => {
                let (first, last) = (self.sheet(first)?, self.sheet(last)?);
                let internal = self.book_index(SupBook::Internal);
                Some(self.xti((internal, first, last)))
            },
            SheetScope::Deleted => {
                let internal = self.book_index(SupBook::Internal);
                Some(self.xti((internal, -2, -2)))
            },
            SheetScope::External { book, first, last } => {
                let index = self.external_book(*book)?;
                let first_index = first
                    .as_deref()
                    .map_or(-2, |name| self.external_sheet(index, name));
                let last_index = last
                    .as_deref()
                    .map_or(first_index, |name| self.external_sheet(index, name));
                Some(self.xti((index, first_index, last_index)))
            },
        }
    }

    fn name(&mut self, name: &NameRef) -> Option<NameToken> {
        match &name.scope {
            SheetScope::Local | SheetScope::Sheet(_) => {
                let binding = self.bindings.resolve(
                    name,
                    litchi_sheet::names::NameScope::from_sheet(self.current_sheet),
                    |sheet| self.book.sheet_index(sheet),
                    self.syntax,
                )?;
                if self.unavailable.contains(&binding.ordinal) {
                    return None;
                }
                if let Some(deps) = &mut self.dependencies {
                    deps.push(binding.ordinal);
                }
                let index = u16::try_from(binding.ordinal + 1).ok()?;
                // Excel uses NameX for a cell referring to another tab's
                // local name. Keep Name in name bodies for forward references.
                if self.dependencies.is_none()
                    && let litchi_sheet::names::NameScope::Sheet(sheet) = binding.scope
                    && self.current_sheet != Some(sheet)
                {
                    let book = self.book_index(SupBook::Internal);
                    return Some(NameToken::NameX(self.xti((book, -2, -2)), index));
                }
                Some(NameToken::Name(index))
            },
            SheetScope::External { book, first, .. } => {
                let book_index = self.external_book(*book)?;
                if let Some(prepared) = self.prepared.get((*book as usize).checked_sub(1)?) {
                    let index = prepared
                        .as_ref()?
                        .name_index(first.as_deref(), &name.name)?;
                    let ixti = self.xti((book_index, -2, -2));
                    return Some(NameToken::NameX(ixti, u16::try_from(index + 1).ok()?));
                }
                let Some(SupBook::External { names, .. }) =
                    self.books.get_mut(usize::from(book_index))
                else {
                    return None;
                };
                let index = names.intern_user(&name.name)?;
                let ixti = self.xti((book_index, -2, -2));
                Some(NameToken::NameX(ixti, u16_of(index + 1)))
            },
            _ => None,
        }
    }

    fn function(&mut self, function: &Function) -> Option<NameToken> {
        let name = match function {
            Function::Named(name) => name.clone(),
            Function::Custom(name) if name.scope == SheetScope::Local => {
                // A user-defined function: a workbook name when one exists.
                if self
                    .bindings
                    .resolve(
                        name,
                        litchi_sheet::names::NameScope::from_sheet(self.current_sheet),
                        |s| self.book.sheet_index(s),
                        self.syntax,
                    )
                    .is_some()
                {
                    return self.name(name);
                }
                return self.add_in(&name.name);
            },
            Function::Custom(name) => return self.name(name),
        };
        let bare = formula_expr::extension::spelling(&name);
        if formula_expr::extension::toolpak(bare) {
            return self.add_in(bare);
        }
        if !name.starts_with("_xlfn.") && formula_expr::extension::signature(bare).is_none() {
            // An unknown function name: an add-in call.
            return self.add_in(&name);
        }
        let future = format!("_xlfn.{bare}");
        let index = self
            .bindings
            .lookup(&future, litchi_sheet::names::NameScope::Workbook, false)
            .map(|binding| binding.ordinal)
            .unwrap_or_else(|| {
                self.bindings.push(
                    litchi_sheet::names::NameScope::Workbook,
                    None,
                    future.clone(),
                );
                self.names.push(NameRecord {
                    name: future,
                    builtin: None,
                    scope: None,
                    hidden: true,
                    function: true,
                    tokens: Encoded {
                        rgce: vec![0x1C, ErrorValue::Name.code()],
                        extra: Vec::new(),
                    },
                });
                self.names.len() - 1
            });
        Some(NameToken::Name(u16_of(index + 1)))
    }
}

/// The SpreadsheetML spelling of a function BIFF8 calls through a name:
/// functions the shared function table knows lose the `_xlfn.` prefix.
fn function_name(name: &str) -> String {
    let bare = name.strip_prefix("_xlfn.").unwrap_or(name);
    let upper = bare.to_ascii_uppercase();
    if functions::biff12_by_name(&upper).is_some() {
        upper
    } else if name.starts_with("_xlfn.") {
        format!("_xlfn.{bare}")
    } else {
        bare.to_owned()
    }
}

/// Normalizes function names spelled with the `_xlfn.` prefix.
fn normalized(expr: &Expr) -> Expr {
    let mut expr = expr.clone();
    expr.walk_mut(&mut |node| {
        if let Expr::Call(Function::Named(name), _) = node
            && name.starts_with("_xlfn.")
        {
            *name = function_name(name);
        }
    });
    expr
}

/// The XF index layout of the written file.
struct XfLayout {
    /// BIFF XF index of each style format.
    style: Vec<u16>,
    /// BIFF XF index of each cell format.
    cell: Vec<u16>,
    /// The records in BIFF order: (format, is style).
    order: Vec<(Xf, bool)>,
}

/// The cells a ROW record spans, found with one forward pass for rows taken
/// in ascending order.
///
/// The cells of a row are the run of cells with that row starting at the
/// first cell, in cell order, whose row is not below it. Cells are normally
/// in row-major order; for any other order this is still the run the record
/// describes, and the first such cell only moves forward as rows ascend.
struct RowRuns<'c, T> {
    cells: &'c [T],
    position: usize,
}

impl<'c, T: Borrow<Cell>> RowRuns<'c, T> {
    fn new(cells: &'c [T]) -> Self {
        Self { cells, position: 0 }
    }

    /// The run of `row`; rows must be asked for in ascending order.
    fn run(&mut self, row: u32) -> &'c [T] {
        while self
            .cells
            .get(self.position)
            .is_some_and(|cell| cell.borrow().row < row)
        {
            self.position += 1;
        }
        let rest = &self.cells[self.position..];
        let length = rest
            .iter()
            .take_while(|&cell| cell.borrow().row == row)
            .count();
        &rest[..length]
    }
}

/// The array formula ranges of one sheet, in cell order, indexed by the rows
/// they cover so that a cell finds the first range containing it without
/// scanning every range.
struct ArrayIndex {
    /// The ranges, in the order of their anchor cells.
    ranges: Vec<Range>,
    /// For each row of the sheet's sorted row list, the ascending indices of
    /// the ranges covering it; `None` when the index would outgrow the
    /// budget, and every lookup then scans `ranges`.
    by_row: Option<Vec<Vec<u32>>>,
}

impl ArrayIndex {
    /// Indexes the array formula ranges of `cells` against `rows`, the
    /// sorted, deduplicated rows that will be written.
    fn new(
        cells: &[impl Borrow<Cell>],
        rows: &[u32],
        formulas: &HashMap<(u32, u32), Encoded>,
    ) -> Self {
        let ranges: Vec<Range> = cells
            .iter()
            .filter_map(|cell| {
                let cell = cell.borrow();
                let FormulaKind::Array(range) = &cell.formula.as_deref()?.kind else {
                    return None;
                };
                // A formula outside BIFF8's limits falls back to its cache.
                // Its members must also keep their cached values, since
                // there will be no Array record for a PtgExp to point at.
                formulas
                    .contains_key(&(cell.row, cell.column))
                    .then_some(*range)
            })
            .collect();
        if ranges.is_empty() {
            return Self {
                ranges,
                by_row: None,
            };
        }
        let spans: Vec<(usize, usize)> = ranges
            .iter()
            .map(|range| {
                let first = rows.partition_point(|row| *row < range.first_row);
                let last = rows.partition_point(|row| *row <= range.last_row);
                (first, last.max(first))
            })
            .collect();
        let entries: usize = spans.iter().map(|(first, last)| last - first).sum();
        let budget = cells.len().saturating_mul(4).saturating_add(4096);
        let by_row = (entries <= budget && u32::try_from(ranges.len()).is_ok()).then(|| {
            let mut by_row = vec![Vec::new(); rows.len()];
            for (index, (first, last)) in spans.iter().enumerate() {
                let index = u32::try_from(index).unwrap_or(u32::MAX);
                for covered in &mut by_row[*first..*last] {
                    covered.push(index);
                }
            }
            by_row
        });
        Self { ranges, by_row }
    }

    /// The first range, in cell order, that contains the cell.
    fn find(&self, rows: &[u32], row: u32, column: u32) -> Option<Range> {
        if self.ranges.is_empty() {
            return None;
        }
        let covering = self
            .by_row
            .as_ref()
            .zip(rows.binary_search(&row).ok())
            .map(|(by_row, position)| &by_row[position]);
        match covering {
            Some(indices) => indices
                .iter()
                .map(|index| self.ranges[*index as usize])
                .find(|range| range.contains(row, column)),
            None => self
                .ranges
                .iter()
                .find(|range| range.contains(row, column))
                .copied(),
        }
    }
}

struct Writer<'a> {
    book: &'a Book,
    pending: bool,
    calculation_mode: crate::CalculationMode,
    first_page: &'a dyn Fn(usize) -> Option<PageNumber>,
    shown_note: &'a dyn Fn(usize, usize) -> bool,
    findings: Vec<Finding>,
    summary: Summary,
    links: Links<'a>,
    /// Encoded formulas per sheet, by (row, column).
    formulas: Vec<HashMap<(u32, u32), Encoded>>,
    xfs: XfLayout,
    /// BIFF palette (56 colours).
    palette: Vec<RGBColor>,
    /// Shared strings and their index.
    sst: Vec<RichText>,
    sst_index: HashMap<RichText, u32>,
    sst_total: u32,
    /// Font BIFF indices of the book's fonts.
    font_index: Vec<u16>,
    sheet_names: Vec<String>,
}

impl<'a> Writer<'a> {
    fn new(
        book: &'a Book,
        projected: Option<&[(usize, String)]>,
        prepared: &'a [Option<ExternalLink>],
    ) -> Self {
        let palette: Vec<RGBColor> = match &book.palette {
            Some(palette) => palette.to_vec(),
            None => crate::palette::DEFAULT_PALETTE
                .iter()
                .map(|color| RGBColor::new(color.red(), color.green(), color.blue()))
                .collect(),
        };
        let mut writer = Self {
            first_page: &|_| None,
            shown_note: &|_, _| false,
            pending: false,
            calculation_mode: crate::CalculationMode::Automatic,
            book,
            findings: Vec::new(),
            summary: Summary::default(),
            links: Links {
                book,
                prepared,
                books: Vec::new(),
                xti: Vec::new(),
                names: Vec::new(),
                bindings: Default::default(),
                syntax: if projected.is_some() {
                    litchi_sheet::names::NameSyntax::SpreadsheetMl
                } else {
                    litchi_sheet::names::NameSyntax::Biff
                },
                current_sheet: None,
                dependencies: None,
                unavailable: Default::default(),
            },
            formulas: Vec::new(),
            xfs: XfLayout {
                style: Vec::new(),
                cell: Vec::new(),
                order: Vec::new(),
            },
            palette,
            sst: Vec::new(),
            sst_index: HashMap::new(),
            sst_total: 0,
            font_index: Vec::new(),
            sheet_names: Vec::new(),
        };
        writer.sheet_names();
        writer.layout_xfs();
        for (i, link) in prepared.iter().enumerate() {
            if link.is_some() {
                writer.links.external_book((i + 1) as u32);
            }
        }
        writer.encode_names(projected.unwrap_or_default());
        writer.encode_formulas();
        writer
    }

    /// Sheet names valid in BIFF8: at most 31 characters, unique.
    fn sheet_names(&mut self) {
        for (index, sheet) in self.book.sheets.iter().enumerate() {
            let length = sheet.name.encode_utf16().count();
            let mut name: String = sheet.name.clone();
            if length > MAX_SHEET_NAME {
                self.findings.push(Finding::Shortened {
                    limit: Limit::SheetNameLength,
                    location: Location::Sheet(index),
                    value: length as u64,
                    maximum: MAX_SHEET_NAME as u64,
                });
                name = truncate_units(&name, MAX_SHEET_NAME);
                let mut suffix = 1;
                while self
                    .sheet_names
                    .iter()
                    .any(|held| held.eq_ignore_ascii_case(&name))
                {
                    let tag = format!("~{suffix}");
                    name = format!(
                        "{}{tag}",
                        truncate_units(&sheet.name, MAX_SHEET_NAME - tag.len())
                    );
                    suffix += 1;
                }
            }
            self.sheet_names.push(name);
        }
    }

    /// The palette index of a colour; `default` for automatic.
    fn color_index(&mut self, color: &Color, default: u16) -> u16 {
        let rgb = match color {
            Color::Auto => return default,
            Color::Indexed(index) => {
                return match *index {
                    index @ 8..=63 => index,
                    index @ 0..=7 => index + 8,
                    64 | 0x7FFF => default,
                    index => index.min(0x7F),
                };
            },
            Color::Rgb(rgb) => *rgb,
        };
        let Some((index, exact)) = nearest(rgb, &self.palette) else {
            return default;
        };
        if !exact {
            self.findings.push(Finding::PaletteApproximated);
        }
        u16_of(index + 8)
    }

    fn layout_xfs(&mut self) {
        let styles = &self.book.styles;
        let mut order: Vec<(Xf, bool)> = Vec::new();
        let mut style = vec![0u16; styles.style_xfs.len()];
        for slot in 0..15 {
            let xf = styles
                .style_xfs
                .get(slot)
                .or(styles.style_xfs.first())
                .cloned()
                .unwrap_or(Xf {
                    parent: None,
                    ..Xf::default()
                });
            if let Some(index) = style.get_mut(slot) {
                *index = u16_of(order.len());
            }
            order.push((xf, true));
        }
        let mut cell = vec![15u16; styles.cell_xfs.len()];
        let available = MAX_XFS - 15 - styles.style_xfs.len().saturating_sub(15);
        for (index, xf) in styles.cell_xfs.iter().enumerate() {
            if index >= available {
                self.findings.push(Finding::Shortened {
                    limit: Limit::CellFormats,
                    location: Location::Workbook,
                    value: styles.cell_xfs.len() as u64,
                    maximum: available as u64,
                });
                break;
            }
            cell[index] = u16_of(order.len());
            order.push((xf.clone(), false));
        }
        if order.len() == 15 {
            order.push((Xf::default(), false));
        }
        for (index, xf) in styles.style_xfs.iter().enumerate().skip(15) {
            style[index] = u16_of(order.len());
            order.push((xf.clone(), true));
        }
        self.xfs = XfLayout { style, cell, order };
    }

    fn encode_names(&mut self, indexed_operands: &[(usize, String)]) {
        // Every name gets a NAME record first, so formulas can refer to
        // names defined later in the list.
        for name in &self.book.names {
            let scope = match name.scope {
                NameScope::Workbook => litchi_sheet::names::NameScope::Workbook,
                NameScope::Sheet(i) => litchi_sheet::names::NameScope::Sheet(i),
            };
            let builtin = name
                .builtin
                .and_then(|b| litchi_sheet::names::BuiltinName::from_name(b.canonical_name()));
            self.links.bindings.push(scope, builtin, name.name.clone());
            self.links.names.push(NameRecord {
                name: name.name.clone(),
                builtin: name.builtin.map(|builtin| builtin as u8),
                scope: match name.scope {
                    NameScope::Workbook => None,
                    NameScope::Sheet(sheet) => Some(sheet),
                },
                hidden: name.hidden,
                function: name.function,
                tokens: Encoded::default(),
            });
        }
        for (ordinal, operand) in indexed_operands {
            self.links.bindings.bind_indexed_operand(operand, *ordinal);
        }
        let mut dependencies = Vec::with_capacity(self.book.names.len());
        let mut failed = Vec::new();
        for (index, name) in self.book.names.iter().enumerate() {
            self.links.dependencies = Some(Vec::new());
            self.links.current_sheet =
                Some(self.links.bindings.entries()[index].scope.formula_sheet());
            let encoded = name
                .formula
                .as_ref()
                .ok_or(EncodeError::Reference)
                .and_then(|formula| {
                    formula_expr::encode(&normalized(formula), Root::Name, &mut self.links)
                });
            dependencies.push(self.links.dependencies.take().unwrap_or_default());
            match encoded {
                Ok(tokens) => self.links.names[index].tokens = tokens,
                Err(error) => {
                    self.findings.push(Finding::NameNotEncoded { index, error });
                    failed.push(index);
                },
            }
        }
        if failed.is_empty() {
            return;
        }
        self.links.unavailable =
            litchi_sheet::names::unavailable_names(&dependencies, failed.iter().copied());
        // Keep ordinals stable while preventing a live alias from resolving
        // to an error. All consumers subsequently take the cache/loss path.
        for (index, record) in self.links.names.iter_mut().enumerate() {
            if self.links.unavailable.contains(&index) {
                if failed.binary_search(&index).is_err() {
                    self.findings.push(Finding::NameNotEncoded {
                        index,
                        error: EncodeError::Reference,
                    });
                }
                record.tokens = Encoded {
                    rgce: vec![0x1c, ErrorValue::Ref.code()],
                    extra: Vec::new(),
                };
            }
        }
    }

    fn encode_formulas(&mut self) {
        for (sheet_index, sheet) in self.book.sheets.iter().enumerate() {
            let mut encoded = HashMap::new();
            self.links.current_sheet = Some(sheet_index);
            for cell in &sheet.cells {
                let Some(formula) = &cell.formula else {
                    continue;
                };
                if cell.row > MAX_ROW || cell.column > MAX_COLUMN {
                    continue;
                }
                let root = match formula.kind {
                    FormulaKind::Normal => Root::Cell,
                    FormulaKind::Array(_) => Root::Array,
                };
                match formula_expr::encode(&normalized(&formula.expr), root, &mut self.links) {
                    Ok(tokens) => {
                        encoded.insert((cell.row, cell.column), tokens);
                    },
                    Err(error) => self.findings.push(Finding::FormulaNotEncoded {
                        location: Location::Cell {
                            sheet: sheet_index,
                            row: cell.row,
                            column: cell.column,
                        },
                        error,
                    }),
                }
            }
            self.formulas.push(encoded);
        }
    }

    /// Encodes a validation or conditional-format formula, which carries no
    /// trailing array data.
    #[inline(never)]
    fn encode_plain(&mut self, formula: &Expr, kind: Kind) -> Result<Vec<u8>, EncodeError> {
        formula_expr::rule::encode(formula, kind, &mut self.links).and_then(|encoded| {
            if encoded.extra.is_empty() {
                Ok(encoded.rgce)
            } else {
                Err(EncodeError::Reference)
            }
        })
    }

    /// Encodes the validations and conditional formats of every sheet.
    fn features(&mut self, indices: &mut Vec<usize>) -> Vec<SheetFeatures> {
        let book = self.book;
        let mut out = Vec::new();
        for (index, sheet) in book.sheets.iter().enumerate() {
            let mut features = SheetFeatures::default();
            for note in 0..sheet.notes.len() {
                features.shown_notes.push((self.shown_note)(index, note));
            }
            self.links.current_sheet = Some(index);
            for (rule_index, validation) in sheet.validations.iter().enumerate() {
                let list = validation.kind == ValidationKind::List
                    && matches!(validation.formula1, Some(Expr::Text(_)));
                let origin = validation
                    .ranges
                    .first()
                    .map(|range| (range.first_row, range.first_column));
                let kind = if validation.kind == ValidationKind::List {
                    Kind::ListSource(origin)
                } else {
                    Kind::Validation(origin)
                };
                let mut encode = |formula: &Option<Expr>| match formula {
                    None => Ok(Vec::new()),
                    Some(Expr::Text(items)) if list => {
                        let joined = items.replace(',', "\0");
                        formula_expr::encode(&Expr::Text(joined), Root::Cell, &mut self.links)
                            .map(|encoded| encoded.rgce)
                    },
                    Some(formula) => self.encode_plain(formula, kind),
                };
                let formulas = encode(&validation.formula1)
                    .and_then(|first| encode(&validation.formula2).map(|second| (first, second)));
                let Ok((formula1, formula2)) = formulas else {
                    indices.push(rule_index);
                    self.findings.push(Finding::FeatureFormulaNotEncoded {
                        item: Item::Validation,
                        sheet: index,
                    });
                    continue;
                };
                features.validations.push(feature::Validation {
                    ranges: validation.ranges.iter().map(area).collect(),
                    kind: validation.kind as u8,
                    operator: validation.operator as u8,
                    error_style: validation.error_style as u8,
                    formula1,
                    formula2,
                    list,
                    allow_blank: validation.allow_blank,
                    suppress_dropdown: !validation.show_dropdown,
                    show_input: validation.show_input,
                    show_error: validation.show_error,
                    prompt_title: validation.prompt_title.clone(),
                    prompt: validation.prompt.clone(),
                    error_title: validation.error_title.clone(),
                    error: validation.error.clone(),
                });
            }
            for (rule_index, format) in sheet.conditional_formats.iter().enumerate() {
                let origin = litchi_sheet::formula::rule_origin(
                    format.ranges.iter().map(|r| (r.first_row, r.first_column)),
                );
                let rule = match &format.rule {
                    FormatRule::CellIs { operator, formulas } => {
                        let first = formulas
                            .first()
                            .map(|formula| self.encode_plain(formula, Kind::Format(origin)))
                            .transpose();
                        let second = formulas
                            .get(1)
                            .map(|formula| self.encode_plain(formula, Kind::Format(origin)))
                            .transpose();
                        match (first, second) {
                            (Ok(first), Ok(second)) => Some(feature::FormatRule::CellIs {
                                operator: *operator as u8 + 1,
                                formulas: [first.unwrap_or_default(), second.unwrap_or_default()],
                            }),
                            _ => None,
                        }
                    },
                    FormatRule::Expression(formula) => self
                        .encode_plain(formula, Kind::Format(origin))
                        .ok()
                        .map(feature::FormatRule::Expression),
                    FormatRule::Top { top, percent, rank } => Some(feature::FormatRule::TopN {
                        top: *top,
                        percent: *percent,
                        rank: *rank,
                    }),
                    FormatRule::IconSet {
                        set,
                        thresholds,
                        reverse,
                        show_value,
                    } => thresholds
                        .iter()
                        .map(|threshold| {
                            let formula = threshold
                                .formula
                                .as_ref()
                                .map(|formula| self.encode_plain(formula, Kind::Format(origin)))
                                .transpose()
                                .ok()?;
                            let bound = feature::Threshold {
                                kind: threshold.kind,
                                number: threshold.number,
                                formula,
                            };
                            Some((bound, threshold.inclusive))
                        })
                        .collect::<Option<Vec<_>>>()
                        .map(|thresholds| feature::FormatRule::ComparedIconSet {
                            set: *set,
                            thresholds,
                            reverse: *reverse,
                            show_value: *show_value,
                        }),
                };
                let Some(rule) = rule else {
                    indices.push(rule_index);
                    self.findings.push(Finding::FeatureFormulaNotEncoded {
                        item: Item::ConditionalFormat,
                        sheet: index,
                    });
                    continue;
                };
                let style = self.format_style(&format.style);
                features.formats.push(feature::Format {
                    ranges: format.ranges.iter().map(area).collect(),
                    rule,
                    style,
                    stop_if_true: format.stop_if_true,
                });
            }
            out.push(features);
        }
        out
    }

    fn format_style(&mut self, style: &FormatStyle) -> feature::Style {
        let mut out = feature::Style {
            bold: style.bold,
            italic: style.italic,
            strike: style.strike,
            underline: style.underline.map(|underline| match underline {
                Underline::None => 0,
                Underline::Double | Underline::DoubleAccounting => 2,
                Underline::Single | Underline::SingleAccounting => 1,
            }),
            ..feature::Style::default()
        };
        if let Some(color) = &style.font_color {
            out.font_color = Some(self.color_index(color, 0x7FFF));
        }
        if let Some(color) = &style.fill {
            out.fill = u8::try_from(self.color_index(color, 0x41)).ok();
        }
        out
    }
}

impl Prepared {
    fn finish(
        mut self,
        book: &Book,
        options: crate::OpenOptions<'_>,
    ) -> Result<Written, WriteError> {
        let mut output = std::io::Cursor::new(Vec::new());
        self.ole
            .write_to(&mut output)
            .map_err(WriteError::Container)?;
        let package =
            Package::from_owned_bytes(output.into_inner(), options).map_err(WriteError::Reopen)?;
        let package = self.apply_features(package, book)?;
        Ok(Written {
            package,
            findings: self.findings,
            summary: self.summary,
        })
    }

    /// Adds notes, hyperlinks, validations, conditional formats and auto
    /// filters to the written package; an item the edit refuses is left out.
    fn apply_features(&mut self, package: Package, book: &Book) -> Result<Package, WriteError> {
        let features = &self.features;
        let has_any = book.sheets.iter().any(|sheet| {
            !sheet.notes.is_empty() || !sheet.hyperlinks.is_empty() || sheet.autofilter.is_some()
        }) || features
            .iter()
            .any(|sheet| !sheet.validations.is_empty() || !sheet.formats.is_empty());
        if !has_any {
            return Ok(package);
        }
        let Ok(mut edit) = package.edit_sheet_features() else {
            self.findings.push(Finding::Refused {
                item: Item::SheetFeatures,
                location: Location::Workbook,
            });
            return Ok(package);
        };
        for (index, sheet) in book.sheets.iter().enumerate() {
            let location = Location::Sheet(index);
            for (position, note) in sheet.notes.iter().enumerate() {
                let placed = u16::try_from(note.row)
                    .ok()
                    .zip(u16::try_from(note.column).ok())
                    .is_some_and(|(row, column)| {
                        let author: String = note.author.chars().take(54).collect();
                        let shown = features
                            .get(index)
                            .is_some_and(|sheet| sheet.shown_notes.get(position) == Some(&true));
                        edit.add_shown_note(index, (row, column), &author, &note.text, shown)
                            .is_ok()
                    });
                if placed {
                    self.summary.notes += 1;
                } else {
                    self.findings.push(Finding::Refused {
                        item: Item::Note,
                        location: Location::Cell {
                            sheet: index,
                            row: note.row,
                            column: note.column,
                        },
                    });
                }
            }
            for link in &sheet.hyperlinks {
                let spec = feature::Hyperlink {
                    area: area(&link.range),
                    url: link.target.clone(),
                    location: link.location.clone(),
                    display: link.display.clone(),
                    tooltip: link.tooltip.clone(),
                };
                if link.range.first_row <= MAX_ROW
                    && link.range.first_column <= MAX_COLUMN
                    && edit.add_hyperlink(index, &spec).is_ok()
                {
                    self.summary.hyperlinks += 1;
                } else {
                    self.findings.push(Finding::Refused {
                        item: Item::Hyperlink,
                        location,
                    });
                }
            }
            if let Some(sheet_features) = features.get(index) {
                for spec in &sheet_features.validations {
                    if edit.add_validation(index, spec).is_ok() {
                        self.summary.validations += 1;
                    } else {
                        self.findings.push(Finding::Refused {
                            item: Item::Validation,
                            location,
                        });
                    }
                }
                for format in &sheet_features.formats {
                    if edit.add_format(index, format).is_ok() {
                        self.summary.conditional_formats += 1;
                    } else {
                        self.findings.push(Finding::Refused {
                            item: Item::ConditionalFormat,
                            location,
                        });
                    }
                }
            }
            if let Some(range) = &sheet.autofilter
                && edit.set_auto_filter(index, Some(area(range))).is_err()
            {
                self.findings.push(Finding::Refused {
                    item: Item::AutoFilter,
                    location,
                });
            }
        }
        match edit.commit() {
            Ok(commit) => Ok(commit.into_package()),
            Err(error) => Err(WriteError::SheetFeatures(error)),
        }
    }
}

impl Writer<'_> {
    fn workbook_stream(&mut self) -> Vec<u8> {
        // Shared strings are collected while the sheets are written, so the
        // sheets go into a buffer first and the globals follow.
        let mut sheets: Vec<Vec<u8>> = Vec::new();
        for index in 0..self.book.sheets.len() {
            sheets.push(self.sheet_stream(index));
        }
        let mut globals = Records::default();
        let boundsheet_offsets = self.globals(&mut globals);
        let mut stream = globals.data;
        let mut position = stream.len();
        for (index, sheet) in sheets.iter().enumerate() {
            let offset = u32::try_from(position).unwrap_or(u32::MAX).to_le_bytes();
            let at = boundsheet_offsets[index];
            stream[at..at + 4].copy_from_slice(&offset);
            position += sheet.len();
        }
        for sheet in sheets {
            stream.extend_from_slice(&sheet);
        }
        stream
    }

    fn bof(records: &mut Records, kind: u16) {
        let mut payload = Vec::with_capacity(16);
        payload.extend_from_slice(&0x0600_u16.to_le_bytes());
        payload.extend_from_slice(&kind.to_le_bytes());
        payload.extend_from_slice(&0x0DBB_u16.to_le_bytes());
        payload.extend_from_slice(&0x07CC_u16.to_le_bytes());
        payload.extend_from_slice(&0x0000_00C1_u32.to_le_bytes());
        payload.extend_from_slice(&0x0000_0406_u32.to_le_bytes());
        records.push(0x0809, &payload);
    }

    /// Writes the globals substream and returns the offsets of the
    /// BOUNDSHEET position fields.
    fn globals(&mut self, records: &mut Records) -> Vec<usize> {
        Self::bof(records, 0x0005);
        records.push(0x00E1, &1200_u16.to_le_bytes());
        records.push(0x00C1, &[0, 0]);
        records.push(0x00E2, &[]);
        let mut access = Vec::with_capacity(112);
        unicode_string(&mut access, "Litchi");
        access.resize(112, b' ');
        records.push(0x005C, &access);
        records.push(0x0042, &1200_u16.to_le_bytes());
        records.push(0x0161, &[0, 0]);
        let mut tab_ids = Vec::new();
        for index in 0..self.book.sheets.len() {
            tab_ids.extend_from_slice(&u16_of(index + 1).to_le_bytes());
        }
        records.push(0x013D, &tab_ids);
        records.push(0x009C, &14_u16.to_le_bytes());
        let protection = &self.book.protection;
        records.push(0x0019, &u16::from(protection.windows).to_le_bytes());
        records.push(0x0012, &u16::from(protection.structure).to_le_bytes());
        records.push(0x0013, &protection.password_hash.unwrap_or(0).to_le_bytes());
        records.push(0x01AF, &[0, 0]);
        records.push(0x01BC, &[0, 0]);
        let mut window = Vec::with_capacity(18);
        for value in [0x0168_u16, 0x001E, 0x4000, 0x2000, 0x0038] {
            window.extend_from_slice(&value.to_le_bytes());
        }
        let selected = self
            .book
            .sheets
            .iter()
            .enumerate()
            .filter(|(index, sheet)| sheet.view.selected || *index == self.book.active_sheet)
            .count()
            .max(1);
        window.extend_from_slice(&u16_of(self.book.active_sheet).to_le_bytes());
        window.extend_from_slice(&u16_of(self.book.first_visible_sheet).to_le_bytes());
        window.extend_from_slice(&u16_of(selected).to_le_bytes());
        window.extend_from_slice(&600_u16.to_le_bytes());
        records.push(0x003D, &window);
        records.push(0x0040, &[0, 0]);
        records.push(0x008D, &[0, 0]);
        records.push(0x0022, &u16::from(self.book.date1904).to_le_bytes());
        records.push(0x000E, &1_u16.to_le_bytes());
        records.push(0x01B7, &[0, 0]);
        records.push(0x00DA, &[0, 0]);
        self.fonts(records);
        self.formats(records);
        self.xf_records(records);
        self.style_records(records);
        if self.book.palette.is_some() {
            let mut payload = Vec::with_capacity(2 + 56 * 4);
            payload.extend_from_slice(&56_u16.to_le_bytes());
            for color in &self.palette {
                payload.extend_from_slice(&[color.r, color.g, color.b, 0]);
            }
            records.push(0x0092, &payload);
        }
        records.push(0x0160, &1_u16.to_le_bytes());
        let mut offsets = Vec::new();
        for (index, sheet) in self.book.sheets.iter().enumerate() {
            let mut payload = vec![0; 4];
            payload.push(match sheet.visibility {
                Visibility::Visible => 0,
                Visibility::Hidden => 1,
                Visibility::VeryHidden => 2,
            });
            payload.push(0);
            short_string(&mut payload, &self.sheet_names[index]);
            offsets.push(records.data.len() + 4);
            records.push(0x0085, &payload);
        }
        records.push(0x008C, &[1, 0, 1, 0]);
        self.links_records(records);
        self.name_records(records);
        self.sst_records(records);
        records.push(0x000A, &[]);
        offsets
    }

    fn fonts(&mut self, records: &mut Records) {
        let fonts = &self.book.styles.fonts;
        let mut index_of = Vec::with_capacity(fonts.len());
        let default_font = fonts.first().cloned().unwrap_or_default();
        let total = fonts.len().max(4);
        for (written, position) in (0..total).enumerate() {
            if position >= MAX_FONTS {
                self.findings.push(Finding::Shortened {
                    limit: Limit::Fonts,
                    location: Location::Workbook,
                    value: fonts.len() as u64,
                    maximum: MAX_FONTS as u64,
                });
                break;
            }
            let font = fonts.get(position).unwrap_or(&default_font).clone();
            let color = self.color_index(&font.color, 0x7FFF);
            let mut payload = Vec::new();
            payload.extend_from_slice(&font.height.max(20).to_le_bytes());
            let mut flags = 0u16;
            for (set, bit) in [
                (font.italic, 0x0002),
                (font.strike, 0x0008),
                (font.outline, 0x0010),
                (font.shadow, 0x0020),
            ] {
                if set {
                    flags |= bit;
                }
            }
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.extend_from_slice(&color.to_le_bytes());
            payload.extend_from_slice(&(if font.bold { 700_u16 } else { 400 }).to_le_bytes());
            let script: u16 = match font.script {
                Script::Baseline => 0,
                Script::Superscript => 1,
                Script::Subscript => 2,
            };
            payload.extend_from_slice(&script.to_le_bytes());
            payload.push(model::underline_code(font.underline));
            payload.push(font.family);
            payload.push(font.charset);
            payload.push(0);
            short_string(&mut payload, &font.name);
            records.push(0x0031, &payload);
            if position < fonts.len() {
                // BIFF8 has no font index 4.
                index_of.push(u16_of(if written >= 4 { written + 1 } else { written }));
            }
        }
        self.font_index = index_of;
    }

    fn formats(&mut self, records: &mut Records) {
        let formats = &self.book.styles.number_formats;
        for (count, (id, code)) in formats.iter().enumerate() {
            if count >= MAX_NUMBER_FORMATS {
                self.findings.push(Finding::Shortened {
                    limit: Limit::NumberFormats,
                    location: Location::Workbook,
                    value: formats.len() as u64,
                    maximum: MAX_NUMBER_FORMATS as u64,
                });
                break;
            }
            let mut payload = Vec::new();
            payload.extend_from_slice(&id.to_le_bytes());
            unicode_string(&mut payload, &truncate_units(code, 255));
            records.push(0x041E, &payload);
        }
    }

    fn xf_records(&mut self, records: &mut Records) {
        let order = std::mem::take(&mut self.xfs.order);
        for (xf, is_style) in &order {
            let payload = self.xf_payload(xf, *is_style);
            records.push(0x00E0, &payload);
        }
        self.xfs.order = order;
    }

    fn xf_payload(&mut self, xf: &Xf, is_style: bool) -> Vec<u8> {
        let styles = &self.book.styles;
        let font = self.font_index.get(xf.font as usize).copied().unwrap_or(0);
        let fill = styles
            .fills
            .get(xf.fill as usize)
            .cloned()
            .unwrap_or_default();
        let border = styles
            .borders
            .get(xf.border as usize)
            .copied()
            .unwrap_or_default();
        let mut payload = Vec::with_capacity(20);
        payload.extend_from_slice(&font.to_le_bytes());
        payload.extend_from_slice(&xf.number_format.to_le_bytes());
        let mut flags = 0u16;
        if xf.locked {
            flags |= 0x0001;
        }
        if xf.hidden {
            flags |= 0x0002;
        }
        if is_style {
            flags |= 0x0004 | 0xFFF0;
        } else {
            if xf.quote_prefix {
                flags |= 0x0008;
            }
            let parent = xf
                .parent
                .and_then(|parent| self.xfs.style.get(parent as usize).copied())
                .unwrap_or(0);
            flags |= (parent & 0x0FFF) << 4;
        }
        payload.extend_from_slice(&flags.to_le_bytes());
        let alignment = &xf.alignment;
        let mut align = (alignment.horizontal as u8) & 0x07;
        if alignment.wrap {
            align |= 0x08;
        }
        align |= ((alignment.vertical as u8) & 0x07) << 4;
        payload.push(align);
        payload.push(alignment.rotation);
        let mut indent = alignment.indent.min(15) & 0x0F;
        if alignment.shrink {
            indent |= 0x10;
        }
        indent |= ((alignment.reading_order as u8) & 0x03) << 6;
        payload.push(indent);
        payload.push(if is_style { 0x00 } else { 0xFC });
        let line = |style: LineStyle| u32::from(style.code() & 0x0F);
        let left = self.color_index(&border.left.color, 0x40);
        let right = self.color_index(&border.right.color, 0x40);
        let top = self.color_index(&border.top.color, 0x40);
        let bottom = self.color_index(&border.bottom.color, 0x40);
        let diagonal = self.color_index(&border.diagonal.color, 0x40);
        let mut first = line(border.left.style)
            | line(border.right.style) << 4
            | line(border.top.style) << 8
            | line(border.bottom.style) << 12;
        if border.left.style != LineStyle::None {
            first |= u32::from(left & 0x7F) << 16;
        }
        if border.right.style != LineStyle::None {
            first |= u32::from(right & 0x7F) << 23;
        }
        if border.diagonal_down {
            first |= 1 << 30;
        }
        if border.diagonal_up {
            first |= 1 << 31;
        }
        payload.extend_from_slice(&first.to_le_bytes());
        let mut second = 0u32;
        if border.top.style != LineStyle::None {
            second |= u32::from(top & 0x7F);
        }
        if border.bottom.style != LineStyle::None {
            second |= u32::from(bottom & 0x7F) << 7;
        }
        if border.diagonal.style != LineStyle::None {
            second |= u32::from(diagonal & 0x7F) << 14;
            second |= line(border.diagonal.style) << 21;
        }
        let pattern = u32::from(fill.pattern.code() & 0x3F);
        second |= pattern << 26;
        payload.extend_from_slice(&second.to_le_bytes());
        let (fore, back) = if pattern == 0 {
            (0x40, 0x41)
        } else {
            (
                self.color_index(&fill.foreground, 0x40),
                self.color_index(&fill.background, 0x41),
            )
        };
        let colors = (fore & 0x7F) | (back & 0x7F) << 7;
        payload.extend_from_slice(&colors.to_le_bytes());
        payload
    }

    fn style_records(&self, records: &mut Records) {
        let mut normal_written = false;
        for style in &self.book.styles.cell_styles {
            let xf = self.xfs.style.get(style.xf as usize).copied().unwrap_or(0) & 0x0FFF;
            let mut payload = Vec::new();
            match &style.kind {
                CellStyleKind::BuiltIn { id, outline_level } => {
                    if *id == 0 {
                        if normal_written {
                            continue;
                        }
                        normal_written = true;
                    }
                    payload.extend_from_slice(&(xf | 0x8000).to_le_bytes());
                    payload.push(*id);
                    payload.push(if *id == 1 || *id == 2 {
                        *outline_level
                    } else {
                        0xFF
                    });
                },
                CellStyleKind::User(name) => {
                    payload.extend_from_slice(&xf.to_le_bytes());
                    unicode_string(&mut payload, &truncate_units(name, 255));
                },
            }
            records.push(0x0293, &payload);
        }
        if !normal_written {
            records.push(0x0293, &[0x00, 0x80, 0x00, 0xFF]);
        }
    }

    fn links_records(&self, records: &mut Records) {
        if self.links.books.is_empty() && self.links.xti.is_empty() {
            return;
        }
        let external_names = |records: &mut Records, names: &litchi_sheet::names::NameTable| {
            for name in names.entries() {
                let mut payload = vec![0, 0, 0, 0, 0, 0];
                short_string(&mut payload, &name.spelling);
                payload.extend_from_slice(&[0x02, 0x00, 0x1C, 0x17]);
                records.push(0x0023, &payload);
            }
        };
        for book in &self.links.books {
            match book {
                SupBook::Internal => {
                    let mut payload = Vec::new();
                    payload.extend_from_slice(&u16_of(self.book.sheets.len()).to_le_bytes());
                    payload.extend_from_slice(&0x0401_u16.to_le_bytes());
                    records.push(0x01AE, &payload);
                },
                SupBook::AddIn { names } => {
                    records.push(0x01AE, &[0x01, 0x00, 0x01, 0x3A]);
                    external_names(records, names);
                },
                SupBook::External {
                    book,
                    sheets,
                    names,
                } => {
                    if let Some(Some(link)) =
                        self.links.prepared.get((*book as usize).saturating_sub(1))
                    {
                        records.data.extend_from_slice(&link.data);
                        continue;
                    }
                    let target = self
                        .book
                        .external_books
                        .get(usize::try_from(*book).unwrap_or(1).saturating_sub(1))
                        .map(|book| book.target.clone())
                        .unwrap_or_default();
                    let mut payload = Vec::new();
                    payload.extend_from_slice(&u16_of(sheets.len()).to_le_bytes());
                    let path = encode_virtual_path(&target);
                    let units: Vec<u16> = path.encode_utf16().collect();
                    payload.extend_from_slice(&u16_of(units.len()).to_le_bytes());
                    push_chars(&mut payload, &units);
                    for sheet in sheets {
                        unicode_string(&mut payload, sheet);
                    }
                    records.push(0x01AE, &payload);
                    external_names(records, names);
                },
            }
        }
        let mut payload = Vec::new();
        payload.extend_from_slice(&u16_of(self.links.xti.len()).to_le_bytes());
        for (book, first, last) in &self.links.xti {
            payload.extend_from_slice(&book.to_le_bytes());
            payload.extend_from_slice(&first.to_le_bytes());
            payload.extend_from_slice(&last.to_le_bytes());
        }
        records.push(0x0017, &payload);
    }

    fn name_records(&self, records: &mut Records) {
        for record in &self.links.names {
            let mut flags = 0u16;
            if record.hidden {
                flags |= 0x0001;
            }
            if record.function {
                flags |= 0x0002 | 0x0008;
            }
            if record.builtin.is_some() {
                flags |= 0x0020;
            }
            let name_units: Vec<u16> = match record.builtin {
                Some(code) => vec![u16::from(code)],
                None => record.name.encode_utf16().take(255).collect(),
            };
            let mut payload = Vec::new();
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.push(0);
            payload.push(u8::try_from(name_units.len()).unwrap_or(255));
            payload.extend_from_slice(&u16_of(record.tokens.rgce.len()).to_le_bytes());
            payload.extend_from_slice(&[0, 0]);
            let itab = record.scope.map_or(0, |sheet| sheet + 1);
            payload.extend_from_slice(&u16_of(itab).to_le_bytes());
            payload.extend_from_slice(&[0, 0, 0, 0]);
            push_chars(&mut payload, &name_units);
            payload.extend_from_slice(&record.tokens.rgce);
            payload.extend_from_slice(&record.tokens.extra);
            records.push(0x0018, &payload);
        }
    }

    fn string_index(&mut self, text: Cow<'_, RichText>) -> u32 {
        self.sst_total += 1;
        if let Some(index) = self.sst_index.get(text.as_ref()) {
            return *index;
        }
        let index = u32::try_from(self.sst.len()).unwrap_or(u32::MAX);
        let text = text.into_owned();
        self.sst.push(text.clone());
        self.sst_index.insert(text, index);
        index
    }

    fn cell_xf(&self, xf: u32) -> u16 {
        self.xfs.cell.get(xf as usize).copied().unwrap_or(15)
    }

    fn sheet_stream(&mut self, index: usize) -> Vec<u8> {
        let book = self.book;
        let sheet: &Sheet = &book.sheets[index];
        let mut records = Records::default();
        Self::bof(&mut records, 0x0010);
        if self.pending {
            records.push(
                crate::calculation::UNCALCED_RECORD_TYPE,
                &0_u16.to_le_bytes(),
            );
        }
        records.push(0x000D, &self.calculation_mode.record_value().to_le_bytes());
        records.push(0x000C, &100_u16.to_le_bytes());
        records.push(0x000F, &1_u16.to_le_bytes());
        records.push(0x0011, &0_u16.to_le_bytes());
        records.push(0x0010, &0.001_f64.to_le_bytes());
        records.push(0x005F, &1_u16.to_le_bytes());
        let setup = &sheet.page_setup;
        records.push(0x002A, &u16::from(setup.print_headings).to_le_bytes());
        records.push(0x002B, &u16::from(setup.print_gridlines).to_le_bytes());
        records.push(0x0082, &1_u16.to_le_bytes());
        Self::outline_records(&mut records, sheet);
        Self::page_records(&mut records, sheet, (self.first_page)(index));
        let protection = &sheet.protection;
        if protection.protected {
            records.push(0x0012, &1_u16.to_le_bytes());
            // OBJPROTECT can only say that objects are protected
            // ([MS-XLS] 2.4.188); it is left out when they are not.
            if protection.objects {
                records.push(0x0063, &1_u16.to_le_bytes());
            }
            records.push(0x00DD, &u16::from(protection.scenarios).to_le_bytes());
            if let Some(hash) = protection.password_hash.filter(|hash| *hash != 0) {
                records.push(0x0013, &hash.to_le_bytes());
            }
        }
        self.column_records(&mut records, index, sheet);
        // The internal image of a legacy worksheet is already in bounds.
        // Build a filtered list of references only for an oversized input.
        let inside = |cell: &Cell| cell.row <= MAX_ROW && cell.column <= MAX_COLUMN;
        let mut dropped_cells = 0u64;
        let mut largest = (0u32, 0u32);
        for cell in &sheet.cells {
            if !inside(cell) {
                dropped_cells += 1;
                largest = (largest.0.max(cell.row), largest.1.max(cell.column));
            }
        }
        if dropped_cells > 0 {
            let (limit, value, maximum) = if largest.0 > MAX_ROW {
                (
                    Limit::Rows,
                    u64::from(largest.0) + 1,
                    u64::from(MAX_ROW) + 1,
                )
            } else {
                (
                    Limit::Columns,
                    u64::from(largest.1) + 1,
                    u64::from(MAX_COLUMN) + 1,
                )
            };
            self.findings.push(Finding::LimitDropped {
                item: Item::Cells,
                limit,
                location: Location::Sheet(index),
                value,
                maximum,
            });
            let cells: Vec<_> = sheet.cells.iter().filter(|cell| inside(cell)).collect();
            self.rows_and_cells(&mut records, index, sheet, &cells);
        } else {
            self.rows_and_cells(&mut records, index, sheet, &sheet.cells);
        }
        self.view_records(&mut records, index, sheet);
        if let Some(color) = sheet.tab_color {
            let icv = self.color_index(&color, 0x7F);
            let mut payload = Vec::new();
            payload.extend_from_slice(&0x0862_u16.to_le_bytes());
            payload.extend_from_slice(&[0; 10]);
            payload.extend_from_slice(&0x14_u32.to_le_bytes());
            payload.extend_from_slice(&u32::from(icv & 0x7F).to_le_bytes());
            records.push(0x0862, &payload);
        }
        let merges: Vec<&Range> = sheet
            .merges
            .iter()
            .filter(|merge| merge.first_row <= MAX_ROW && merge.first_column <= MAX_COLUMN)
            .collect();
        for chunk in merges.chunks(1026) {
            let mut payload = Vec::new();
            payload.extend_from_slice(&u16_of(chunk.len()).to_le_bytes());
            for merge in chunk {
                for value in [
                    merge.first_row,
                    merge.last_row.min(MAX_ROW),
                    merge.first_column,
                    merge.last_column.min(MAX_COLUMN),
                ] {
                    payload.extend_from_slice(&u16_of(value as usize).to_le_bytes());
                }
            }
            records.push(0x00E5, &payload);
        }
        if merges.len() < sheet.merges.len() {
            self.findings.push(Finding::LimitDropped {
                item: Item::Merges,
                limit: Limit::Rows,
                location: Location::Sheet(index),
                value: u64::from(MAX_ROW) + 2,
                maximum: u64::from(MAX_ROW) + 1,
            });
        } else {
            self.summary.merges += merges.len() as u64;
        }
        records.push(0x000A, &[]);
        records.data
    }

    /// GUTS, DEFAULTROWHEIGHT and WSBOOL: outline gutters and directions.
    fn outline_records(records: &mut Records, sheet: &Sheet) {
        let row_levels = sheet
            .rows
            .values()
            .map(|row| row.outline)
            .max()
            .unwrap_or(0)
            .min(7);
        let column_levels = sheet
            .columns
            .iter()
            .map(|column| column.outline)
            .max()
            .unwrap_or(0)
            .min(7);
        let gutter = |levels: u8| {
            if levels == 0 {
                0u16
            } else {
                13 * u16::from(levels) + 16
            }
        };
        let count = |levels: u8| if levels > 0 { u16::from(levels) + 1 } else { 0 };
        let mut guts = Vec::new();
        guts.extend_from_slice(&gutter(row_levels).to_le_bytes());
        guts.extend_from_slice(&gutter(column_levels).to_le_bytes());
        guts.extend_from_slice(&count(row_levels).to_le_bytes());
        guts.extend_from_slice(&count(column_levels).to_le_bytes());
        records.push(0x0080, &guts);
        let mut default_height = Vec::new();
        default_height.extend_from_slice(&0_u16.to_le_bytes());
        default_height.extend_from_slice(&sheet.default_row_height.unwrap_or(255).to_le_bytes());
        records.push(0x0225, &default_height);
        let mut wsbool = 0x0401_u16 | 0x0400;
        if sheet.outline_below {
            wsbool |= 0x0040;
        }
        if sheet.outline_right {
            wsbool |= 0x0080;
        }
        if sheet.page_setup.fit_to_page {
            wsbool |= 0x0100;
        }
        records.push(0x0081, &wsbool.to_le_bytes());
    }

    fn column_records(&mut self, records: &mut Records, index: usize, sheet: &Sheet) {
        let default_width = sheet
            .default_column_width
            .unwrap_or(8.0)
            .round()
            .clamp(0.0, 255.0) as u16;
        records.push(0x0055, &default_width.to_le_bytes());
        for column in &sheet.columns {
            if column.first > MAX_COLUMN {
                self.findings.push(Finding::LimitDropped {
                    item: Item::Column,
                    limit: Limit::Columns,
                    location: Location::Column {
                        sheet: index,
                        column: column.first,
                    },
                    value: u64::from(column.first) + 1,
                    maximum: u64::from(MAX_COLUMN) + 1,
                });
                continue;
            }
            if column.last > MAX_COLUMN {
                self.findings.push(Finding::Shortened {
                    limit: Limit::Columns,
                    location: Location::Column {
                        sheet: index,
                        column: column.first,
                    },
                    value: u64::from(column.last) + 1,
                    maximum: u64::from(MAX_COLUMN) + 1,
                });
            }
            let mut payload = Vec::new();
            payload.extend_from_slice(&u16_of(column.first as usize).to_le_bytes());
            payload.extend_from_slice(&u16_of(column.last.min(MAX_COLUMN) as usize).to_le_bytes());
            let width = column
                .width
                .map_or(2340.0, |width| (width * 256.0).round())
                .clamp(0.0, 65_535.0) as u16;
            payload.extend_from_slice(&width.to_le_bytes());
            let xf = column.xf.map_or(15, |xf| self.cell_xf(xf));
            payload.extend_from_slice(&xf.to_le_bytes());
            let mut flags = 0x0002_u16;
            if column.hidden {
                flags |= 0x0001;
            }
            flags |= u16::from(column.outline.min(7)) << 8;
            if column.collapsed {
                flags |= 0x1000;
            }
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.extend_from_slice(&[0, 0]);
            records.push(0x007D, &payload);
        }
    }

    fn page_records(records: &mut Records, sheet: &Sheet, first_page: Option<PageNumber>) {
        let setup = &sheet.page_setup;
        let breaks = |positions: &[u32], maximum: u16| {
            let mut payload = Vec::new();
            payload.extend_from_slice(&u16_of(positions.len()).to_le_bytes());
            for position in positions {
                payload.extend_from_slice(&u16_of(*position as usize).to_le_bytes());
                payload.extend_from_slice(&0_u16.to_le_bytes());
                payload.extend_from_slice(&maximum.to_le_bytes());
            }
            payload
        };
        let rows: Vec<u32> = setup
            .row_breaks
            .iter()
            .copied()
            .filter(|row| *row <= MAX_ROW)
            .collect();
        if !rows.is_empty() {
            records.push(0x001B, &breaks(&rows, 255));
        }
        let columns: Vec<u32> = setup
            .column_breaks
            .iter()
            .copied()
            .filter(|column| *column <= MAX_COLUMN)
            .collect();
        if !columns.is_empty() {
            records.push(0x001A, &breaks(&columns, 65_535));
        }
        for (kind, text) in [(0x0014_u16, &setup.header), (0x0015, &setup.footer)] {
            let mut payload = Vec::new();
            if let Some(text) = text {
                unicode_string(&mut payload, &truncate_units(text, 255));
            }
            records.push(kind, &payload);
        }
        records.push(0x0083, &u16::from(setup.center_horizontally).to_le_bytes());
        records.push(0x0084, &u16::from(setup.center_vertically).to_le_bytes());
        if let Some(margins) = setup.margins {
            records.push(0x0026, &margins.left.to_le_bytes());
            records.push(0x0027, &margins.right.to_le_bytes());
            records.push(0x0028, &margins.top.to_le_bytes());
            records.push(0x0029, &margins.bottom.to_le_bytes());
        }
        if setup.margins.is_some() || first_page.is_some() {
            let mut payload = Vec::new();
            payload.extend_from_slice(&setup.paper_size.unwrap_or(0).to_le_bytes());
            payload.extend_from_slice(&setup.scale.unwrap_or(100).to_le_bytes());
            payload.extend_from_slice(&first_page.unwrap_or(PageNumber::ONE).get().to_le_bytes());
            payload.extend_from_slice(&setup.fit_width.unwrap_or(1).to_le_bytes());
            payload.extend_from_slice(&setup.fit_height.unwrap_or(1).to_le_bytes());
            let mut flags = match setup.orientation {
                Some(Orientation::Landscape) => 0u16,
                Some(Orientation::Portrait) => 0x0002,
                None => 0x0002 | 0x0004,
            };
            if setup.paper_size.is_none() && setup.scale.is_none() && setup.orientation.is_none() {
                flags |= 0x0004;
            }
            if first_page.is_some() {
                flags |= 0x0080;
            }
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.extend_from_slice(&600_u16.to_le_bytes());
            payload.extend_from_slice(&600_u16.to_le_bytes());
            payload.extend_from_slice(&setup.margins.map_or(0.3, |m| m.header).to_le_bytes());
            payload.extend_from_slice(&setup.margins.map_or(0.3, |m| m.footer).to_le_bytes());
            payload.extend_from_slice(&1_u16.to_le_bytes());
            records.push(0x00A1, &payload);
        }
    }

    fn rows_and_cells(
        &mut self,
        records: &mut Records,
        sheet_index: usize,
        sheet: &Sheet,
        cells: &[impl Borrow<Cell>],
    ) {
        let mut rows = Vec::new();
        let mut first_column = u32::MAX;
        let mut last_column = 0;
        for cell in cells {
            let cell = cell.borrow();
            if rows.last() != Some(&cell.row) {
                rows.push(cell.row);
            }
            first_column = first_column.min(cell.column);
            last_column = last_column.max(cell.column);
        }
        let mut dimensions = [0; 14];
        if let (Some(first), Some(last)) = (rows.first(), rows.last()) {
            dimensions[..4].copy_from_slice(&first.to_le_bytes());
            dimensions[4..8].copy_from_slice(&(last + 1).to_le_bytes());
            dimensions[8..10].copy_from_slice(&u16_of(first_column as usize).to_le_bytes());
            dimensions[10..12].copy_from_slice(&u16_of(last_column as usize + 1).to_le_bytes());
        }
        records.push(0x0200, &dimensions);
        rows.extend(sheet.rows.keys().copied().filter(|row| *row <= MAX_ROW));
        rows.sort_unstable();
        rows.dedup();
        // The encoded formulas are only read here; borrow them for the sheet.
        let formulas = std::mem::take(&mut self.formulas[sheet_index]);
        let arrays = ArrayIndex::new(cells, &rows, &formulas);
        let mut row_runs = RowRuns::new(cells);
        let mut cell_position = 0usize;
        for block in rows.chunks(32) {
            for row in block {
                let run = row_runs.run(*row);
                let info = sheet.rows.get(row).copied().unwrap_or_default();
                let mut payload = Vec::with_capacity(16);
                payload.extend_from_slice(&u16_of(*row as usize).to_le_bytes());
                let first = run.first().map_or(0, |cell| cell.borrow().column);
                let last = run.last().map_or(0, |cell| cell.borrow().column + 1);
                payload.extend_from_slice(&u16_of(first as usize).to_le_bytes());
                payload.extend_from_slice(&u16_of(last as usize).to_le_bytes());
                let height = info
                    .height
                    .unwrap_or_else(|| sheet.default_row_height.unwrap_or(255))
                    & 0x7FFF;
                payload.extend_from_slice(&height.to_le_bytes());
                payload.extend_from_slice(&[0, 0, 0, 0]);
                let mut flags = 0x0100_u16 | u16::from(info.outline.min(7));
                if info.collapsed {
                    flags |= 0x0010;
                }
                if info.hidden {
                    flags |= 0x0020;
                }
                if info.height.is_some() {
                    flags |= 0x0040;
                }
                if info.xf.is_some() {
                    flags |= 0x0080;
                }
                payload.extend_from_slice(&flags.to_le_bytes());
                let xf = info.xf.map_or(15, |xf| self.cell_xf(xf)) & 0x0FFF;
                payload.extend_from_slice(&xf.to_le_bytes());
                records.push(0x0208, &payload);
            }
            let last_row = *block.last().unwrap_or(&0);
            while let Some(cell) = cells.get(cell_position) {
                let cell = cell.borrow();
                if cell.row > last_row {
                    break;
                }
                let array = arrays.find(&rows, cell.row, cell.column);
                let encoded = formulas.get(&(cell.row, cell.column));
                self.cell_record(records, sheet_index, cell, encoded, array);
                cell_position += 1;
            }
        }
        self.formulas[sheet_index] = formulas;
        self.summary.cells += cells.len() as u64;
    }

    fn cell_record(
        &mut self,
        records: &mut Records,
        sheet_index: usize,
        cell: &Cell,
        encoded: Option<&Encoded>,
        array: Option<Range>,
    ) {
        let xf = self.cell_xf(cell.xf);
        let [row_low, row_high] = u16_of(cell.row as usize).to_le_bytes();
        let [column_low, column_high] = u16_of(cell.column as usize).to_le_bytes();
        let [xf_low, xf_high] = xf.to_le_bytes();
        let head = [row_low, row_high, column_low, column_high, xf_low, xf_high];
        let array_member = cell.formula.is_none() && array.is_some();
        if encoded.is_some() || array_member {
            self.formula_record(records, sheet_index, cell, &head, encoded, array);
            return;
        }
        // The fixed-size cell records: the head, then at most eight bytes.
        let mut payload = [0u8; 14];
        payload[..6].copy_from_slice(&head);
        let (kind, length) = match &cell.value {
            Value::Blank => (0x0201, 6),
            Value::Number(number) => {
                if let Some(rk) = rk(*number) {
                    payload[6..10].copy_from_slice(&rk.to_le_bytes());
                    (0x027E, 10)
                } else {
                    payload[6..14].copy_from_slice(&number.to_le_bytes());
                    (0x0203, 14)
                }
            },
            Value::Text(text) => {
                let text = self.text(text, sheet_index, cell);
                let isst = self.string_index(text);
                payload[6..10].copy_from_slice(&isst.to_le_bytes());
                (0x00FD, 10)
            },
            Value::Bool(flag) => {
                payload[6..8].copy_from_slice(&[u8::from(*flag), 0]);
                (0x0205, 8)
            },
            Value::Error(error) => {
                payload[6..8].copy_from_slice(&[biff8_error(*error), 1]);
                (0x0205, 8)
            },
        };
        records.push(kind, &payload[..length]);
    }

    /// The text of a cell, shortened to the BIFF8 cell-text limit.
    fn text<'t>(&mut self, text: &'t RichText, sheet: usize, cell: &Cell) -> Cow<'t, RichText> {
        // Fewer bytes than the limit means fewer UTF-16 units too.
        if text.text.len() <= MAX_CELL_TEXT {
            return Cow::Borrowed(text);
        }
        let length = text.text.encode_utf16().count();
        if length <= MAX_CELL_TEXT {
            return Cow::Borrowed(text);
        }
        self.findings.push(Finding::Shortened {
            limit: Limit::CellTextLength,
            location: Location::Cell {
                sheet,
                row: cell.row,
                column: cell.column,
            },
            value: length as u64,
            maximum: MAX_CELL_TEXT as u64,
        });
        let mut text = text.clone();
        text.text = truncate_units(&text.text, MAX_CELL_TEXT);
        text.runs.retain(|run| (run.start as usize) < MAX_CELL_TEXT);
        Cow::Owned(text)
    }

    fn formula_record(
        &mut self,
        records: &mut Records,
        sheet_index: usize,
        cell: &Cell,
        head: &[u8; 6],
        encoded: Option<&Encoded>,
        array: Option<Range>,
    ) {
        let mut payload = Vec::with_capacity(32);
        payload.extend_from_slice(head);
        let mut string = None;
        match &cell.value {
            Value::Number(number) => payload.extend_from_slice(&number.to_le_bytes()),
            Value::Text(text) => {
                let text = self.text(text, sheet_index, cell);
                if text.text.is_empty() {
                    payload.extend_from_slice(&[3, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
                } else {
                    payload.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
                    string = Some(text);
                }
            },
            Value::Bool(flag) => {
                payload.extend_from_slice(&[1, 0, u8::from(*flag), 0, 0, 0, 0xFF, 0xFF]);
            },
            Value::Error(error) => {
                payload.extend_from_slice(&[2, 0, biff8_error(*error), 0, 0, 0, 0xFF, 0xFF]);
            },
            Value::Blank => payload.extend_from_slice(&[3, 0, 0, 0, 0, 0, 0xFF, 0xFF]),
        }
        let anchor_of_array = matches!(
            cell.formula.as_deref().map(|formula| &formula.kind),
            Some(FormulaKind::Array(_))
        );
        let exp;
        let (rgce, extra): (&[u8], &[u8]) = match (array, encoded) {
            (Some(range), _) => {
                let [row_low, row_high] = u16_of(range.first_row as usize).to_le_bytes();
                let [column_low, column_high] = u16_of(range.first_column as usize).to_le_bytes();
                exp = [0x01, row_low, row_high, column_low, column_high];
                (&exp, &[])
            },
            (None, Some(tokens)) => (&tokens.rgce, &tokens.extra),
            (None, None) => (&[], &[]),
        };
        payload.extend_from_slice(&0x0002_u16.to_le_bytes());
        payload.extend_from_slice(&[0, 0, 0, 0]);
        payload.extend_from_slice(&u16_of(rgce.len()).to_le_bytes());
        payload.extend_from_slice(rgce);
        payload.extend_from_slice(extra);
        records.push(0x0006, &payload);
        if let (Some(range), true, Some(tokens)) = (array, anchor_of_array, encoded) {
            let mut payload = Vec::new();
            payload.extend_from_slice(&u16_of(range.first_row as usize).to_le_bytes());
            payload.extend_from_slice(&u16_of(range.last_row.min(MAX_ROW) as usize).to_le_bytes());
            payload.push(u8::try_from(range.first_column).unwrap_or(255));
            payload.push(u8::try_from(range.last_column.min(MAX_COLUMN)).unwrap_or(255));
            payload.extend_from_slice(&0x0002_u16.to_le_bytes());
            payload.extend_from_slice(&[0, 0, 0, 0]);
            payload.extend_from_slice(&u16_of(tokens.rgce.len()).to_le_bytes());
            payload.extend_from_slice(&tokens.rgce);
            payload.extend_from_slice(&tokens.extra);
            records.push(0x0221, &payload);
        }
        if let Some(text) = string {
            let mut payload = Vec::new();
            unicode_string(&mut payload, &text.text);
            records.push(0x0207, &payload);
        }
        self.summary.formulas += 1;
    }

    fn view_records(&self, records: &mut Records, index: usize, sheet: &Sheet) {
        let view = &sheet.view;
        let frozen = matches!(view.pane, Some(Pane::Frozen { rows, columns, .. }) if rows > 0 || columns > 0);
        let mut flags = 0x0020_u16 | 0x0080;
        let active = index == self.book.active_sheet;
        for (set, bit) in [
            (view.formulas, 0x0001),
            (view.gridlines, 0x0002),
            (view.headers, 0x0004),
            (frozen, 0x0008 | 0x0100),
            (view.zeros, 0x0010),
            (view.right_to_left, 0x0040),
            (view.selected || active, 0x0200),
            (active, 0x0400),
            (view.page_layout_break, 0x0800),
        ] {
            if set {
                flags |= bit;
            }
        }
        let mut payload = Vec::new();
        payload.extend_from_slice(&flags.to_le_bytes());
        payload.extend_from_slice(&u16_of(view.top_row.min(MAX_ROW) as usize).to_le_bytes());
        payload.extend_from_slice(&u16_of(view.left_column.min(MAX_COLUMN) as usize).to_le_bytes());
        payload.extend_from_slice(&64_u32.to_le_bytes());
        payload.extend_from_slice(&0_u16.to_le_bytes());
        payload.extend_from_slice(&view.zoom.unwrap_or(0).to_le_bytes());
        payload.extend_from_slice(&[0, 0, 0, 0]);
        records.push(0x023E, &payload);
        if let Some(zoom) = view.zoom.filter(|zoom| *zoom != 100 && *zoom >= 10) {
            let mut payload = Vec::new();
            payload.extend_from_slice(&zoom.to_le_bytes());
            payload.extend_from_slice(&100_u16.to_le_bytes());
            records.push(0x00A0, &payload);
        }
        let mut active_pane = 3u8;
        match view.pane {
            Some(Pane::Frozen {
                rows,
                columns,
                top_row,
                left_column,
            }) if rows > 0 || columns > 0 => {
                active_pane = match (rows > 0, columns > 0) {
                    (true, true) => 0,
                    (true, false) => 2,
                    _ => 1,
                };
                let mut payload = Vec::new();
                payload.extend_from_slice(&u16_of(columns.min(MAX_COLUMN) as usize).to_le_bytes());
                payload.extend_from_slice(&u16_of(rows.min(MAX_ROW) as usize).to_le_bytes());
                payload.extend_from_slice(
                    &u16_of(top_row.max(rows).min(MAX_ROW) as usize).to_le_bytes(),
                );
                payload.extend_from_slice(
                    &u16_of(left_column.max(columns).min(MAX_COLUMN) as usize).to_le_bytes(),
                );
                payload.push(active_pane);
                payload.push(0);
                records.push(0x0041, &payload);
            },
            Some(Pane::Split {
                x,
                y,
                top_row,
                left_column,
            }) if x > 0.0 || y > 0.0 => {
                active_pane = match (y > 0.0, x > 0.0) {
                    (true, true) => 0,
                    (true, false) => 2,
                    _ => 1,
                };
                let mut payload = Vec::new();
                payload.extend_from_slice(&(x.clamp(0.0, 65_535.0) as u16).to_le_bytes());
                payload.extend_from_slice(&(y.clamp(0.0, 65_535.0) as u16).to_le_bytes());
                payload.extend_from_slice(&u16_of(top_row.min(MAX_ROW) as usize).to_le_bytes());
                payload
                    .extend_from_slice(&u16_of(left_column.min(MAX_COLUMN) as usize).to_le_bytes());
                payload.push(active_pane);
                payload.push(0);
                records.push(0x0041, &payload);
            },
            _ => {},
        }
        if let Some((row, column)) = view.active_cell {
            let (row, column) = (row.min(MAX_ROW), column.min(MAX_COLUMN));
            let ranges: Vec<Range> = if view.selection.is_empty() {
                vec![Range::cell(row, column)]
            } else {
                view.selection.iter().take(1000).copied().collect()
            };
            // irefAct names the range holding the active cell.
            let active_range = ranges
                .iter()
                .position(|range| range.contains(row, column))
                .unwrap_or(0);
            let mut payload = vec![active_pane];
            payload.extend_from_slice(&u16_of(row as usize).to_le_bytes());
            payload.extend_from_slice(&u16_of(column as usize).to_le_bytes());
            payload.extend_from_slice(&u16_of(active_range).to_le_bytes());
            payload.extend_from_slice(&u16_of(ranges.len()).to_le_bytes());
            for range in ranges {
                payload.extend_from_slice(
                    &u16_of(range.first_row.min(MAX_ROW) as usize).to_le_bytes(),
                );
                payload
                    .extend_from_slice(&u16_of(range.last_row.min(MAX_ROW) as usize).to_le_bytes());
                payload.push(u8::try_from(range.first_column.min(MAX_COLUMN)).unwrap_or(255));
                payload.push(u8::try_from(range.last_column.min(MAX_COLUMN)).unwrap_or(255));
            }
            records.push(0x001D, &payload);
        }
    }
}

/// The palette entry nearest to `color`, and whether it matches exactly.
fn nearest(color: RGBColor, palette: &[RGBColor]) -> Option<(usize, bool)> {
    let distance = |entry: &RGBColor| {
        let channel = |a: u8, b: u8| u32::from(a.abs_diff(b)).pow(2);
        channel(color.r, entry.r) + channel(color.g, entry.g) + channel(color.b, entry.b)
    };
    palette
        .iter()
        .enumerate()
        .min_by_key(|(_, entry)| distance(entry))
        .map(|(index, entry)| (index, distance(entry) == 0))
}

/// The BIFF8 code of an error; errors BIFF8 lacks become `#N/A`.
fn biff8_error(error: ErrorValue) -> u8 {
    if error.in_biff8() {
        error.code()
    } else {
        ErrorValue::NA.code()
    }
}

/// The RK encoding of a number, when exact.
fn rk(value: f64) -> Option<u32> {
    if value.fract() == 0.0 && value.abs() < f64::from(1 << 29) {
        let integer = value as i32;
        return Some(((integer as u32) << 2) | 0x02);
    }
    let scaled = value * 100.0;
    if scaled.fract() == 0.0 && scaled.abs() < f64::from(1 << 29) && (scaled / 100.0) == value {
        let integer = scaled as i32;
        return Some(((integer as u32) << 2) | 0x03);
    }
    let bits = value.to_bits();
    if bits & 0x0000_0003_FFFF_FFFF == 0 {
        return Some((bits >> 32) as u32 & 0xFFFF_FFFC);
    }
    let bits = scaled.to_bits();
    if bits & 0x0000_0003_FFFF_FFFF == 0 && f64::from_bits(bits) / 100.0 == value {
        return Some(((bits >> 32) as u32 & 0xFFFF_FFFC) | 0x01);
    }
    None
}

/// The first `units` UTF-16 code units of `text`, without splitting a
/// surrogate pair.
fn truncate_units(text: &str, units: usize) -> String {
    let mut count = 0;
    let mut out = String::new();
    for c in text.chars() {
        count += c.len_utf16();
        if count > units {
            break;
        }
        out.push(c);
    }
    out
}

/// Encodes a path or URL as a BIFF8 virtual path ([MS-XLS] 2.5.277).
fn encode_virtual_path(target: &str) -> String {
    if target.contains("://") {
        return format!(
            "\u{1}\u{5}{}{target}",
            char::from(u8::try_from(target.len().min(255)).unwrap_or(255))
        );
    }
    let mut out = String::from("\u{1}");
    let mut rest = target;
    if let Some(stripped) = rest.strip_prefix("\\\\") {
        out.push_str("\u{1}@");
        rest = stripped;
    } else if rest.len() > 2 && rest.as_bytes()[1] == b':' {
        out.push('\u{1}');
        out.push(char::from(rest.as_bytes()[0]));
        rest = rest.get(3..).unwrap_or("");
    }
    while let Some(stripped) = rest
        .strip_prefix("..\\")
        .or_else(|| rest.strip_prefix("../"))
    {
        out.push('\u{4}');
        rest = stripped;
    }
    for c in rest.chars() {
        out.push(if c == '\\' || c == '/' { '\u{3}' } else { c });
    }
    out
}

#[cfg(test)]
mod tests;
