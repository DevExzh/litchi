//! Serializes the neutral model as a BIFF8 (XLS) compound file.
//!
//! The writer emits the Workbook stream record by record ([MS-XLS] 2.1.7):
//! the globals substream (fonts, formats, cell formats, styles, palette,
//! sheets, supporting links, names, shared strings) and one worksheet
//! substream per sheet. Content beyond the BIFF8 limits is reported and
//! left out, so the file always stays valid.

use std::collections::HashMap;

use litchi_core::{FileFormat, RGBColor};

use super::read::function_name;
use crate::error::{Error, LeafError, Result};
use crate::report::{Category, Location, Reason, Recorder, TargetLimit};
use crate::shared::color::nearest;
use crate::sheet::formula::biff8::{self, EncodeContext, EncodeError, NameToken, Root};
use crate::sheet::formula::{ErrorValue, Expr, Function, NameRef, SheetScope, functions};
use crate::sheet::model::{
    Border, Cell, Color, FormulaKind, LineStyle, NameScope, Pane, Range, RichText, Sheet,
    SheetKind, Styles, Value, Visibility, Workbook, Xf,
};
use crate::sheet::numfmt;

/// The last BIFF8 row and column.
const MAX_ROW: u32 = 65_535;
const MAX_COLUMN: u32 = 255;
/// The most characters a cell's text holds.
const MAX_CELL_TEXT: usize = 32_767;
/// The most cell formats Excel 97-2003 keeps.
const MAX_XFS: usize = 4_050;
/// The most fonts.
const MAX_FONTS: usize = 510;
/// The most characters of a sheet name.
const MAX_SHEET_NAME: usize = 31;
/// The largest record payload.
const MAX_RECORD: usize = 8_224;

/// Writes `workbook` as XLS compound-file bytes, with the sheet features
/// to apply through the `litchi-xls` feature edit.
pub(crate) fn write(
    workbook: &Workbook,
    recorder: &mut Recorder<'_>,
) -> Result<(Vec<u8>, Vec<SheetFeatures>)> {
    let mut writer = Writer::new(workbook, recorder)?;
    let features = writer.features()?;
    let stream = writer.workbook_stream()?;
    let mut ole = litchi_cfb::writer::OleWriter::new();
    let write_error = |error| Error::write(FileFormat::Xls, LeafError::Cfb(error));
    ole.create_stream_owned(&["Workbook"], stream)
        .map_err(write_error)?;
    match litchi_ole_common::property_set::summary_properties::SummaryProperties::from_metadata(
        &workbook.properties,
    ) {
        Ok(properties) => {
            if let Ok(Some(streams)) = properties.to_streams() {
                streams.write_into(&mut ole).map_err(write_error)?;
            }
        },
        Err(_) => writer.recorder.degraded(
            Category::Metadata,
            Location::Document,
            Reason::NotRepresentable,
        )?,
    }
    let mut output = std::io::Cursor::new(Vec::new());
    ole.write_to(&mut output).map_err(write_error)?;
    Ok((output.into_inner(), features))
}

/// The encoded validations and conditional formats of one sheet.
#[derive(Default)]
pub(crate) struct SheetFeatures {
    validations: Vec<(usize, litchi_xls::sheet_features::edit::Validation)>,
    formats: Vec<(usize, litchi_xls::sheet_features::edit::Format)>,
}

fn area(range: &Range) -> litchi_xls::sheet_features::Area {
    litchi_xls::sheet_features::Area {
        first_row: u16_of(range.first_row.min(MAX_ROW) as usize),
        last_row: u16_of(range.last_row.min(MAX_ROW) as usize),
        first_column: u16_of(range.first_column.min(MAX_COLUMN) as usize),
        last_column: u16_of(range.last_column.min(MAX_COLUMN) as usize),
    }
}

/// Applies notes, hyperlinks, validations, conditional formats and the
/// auto filter of `workbook` to the written `package`; an item the edit
/// refuses is reported and left out.
pub(crate) fn apply_features(
    package: litchi_xls::Package,
    workbook: &Workbook,
    features: Vec<SheetFeatures>,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_xls::Package> {
    let has_any = workbook.sheets.iter().any(|sheet| {
        !sheet.comments.is_empty() || !sheet.hyperlinks.is_empty() || sheet.autofilter.is_some()
    }) || features
        .iter()
        .any(|sheet| !sheet.validations.is_empty() || !sheet.formats.is_empty());
    if !has_any {
        return Ok(package);
    }
    let Ok(mut edit) = package.edit_sheet_features() else {
        recorder.dropped(Category::Other, Location::Document, Reason::NotYetSupported)?;
        return Ok(package);
    };
    for (index, sheet) in workbook.sheets.iter().enumerate() {
        let location = Location::Sheet { sheet: index };
        for comment in &sheet.comments {
            let placed = u16::try_from(comment.row)
                .ok()
                .zip(u16::try_from(comment.column).ok())
                .is_some_and(|(row, column)| {
                    let author: String = comment.author.chars().take(54).collect();
                    edit.add_note(index, row, column, &author, &comment.text)
                        .is_ok()
                });
            if placed {
                recorder.converted(Category::Comments, 1);
            } else {
                recorder.dropped(
                    Category::Comments,
                    Location::Cell {
                        sheet: index,
                        row: comment.row,
                        column: comment.column,
                    },
                    Reason::NotRepresentable,
                )?;
            }
        }
        for link in &sheet.hyperlinks {
            let spec = litchi_xls::sheet_features::edit::Hyperlink {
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
                recorder.converted(Category::Hyperlinks, 1);
            } else {
                recorder.dropped(Category::Hyperlinks, location, Reason::NotRepresentable)?;
            }
        }
        if let Some(sheet_features) = features.get(index) {
            for (_, spec) in &sheet_features.validations {
                if edit.add_validation(index, spec).is_ok() {
                    recorder.converted(Category::DataValidation, 1);
                } else {
                    recorder.dropped(
                        Category::DataValidation,
                        location,
                        Reason::NotRepresentable,
                    )?;
                }
            }
            for (_, format) in &sheet_features.formats {
                if edit.add_format(index, format).is_ok() {
                    recorder.converted(Category::ConditionalFormatting, 1);
                } else {
                    recorder.dropped(
                        Category::ConditionalFormatting,
                        location,
                        Reason::NotRepresentable,
                    )?;
                }
            }
        }
        if let Some(range) = &sheet.autofilter
            && edit.set_auto_filter(index, Some(area(range))).is_err()
        {
            recorder.dropped(Category::AutoFilters, location, Reason::NotRepresentable)?;
        }
    }
    match edit.commit() {
        Ok(commit) => Ok(commit.into_package()),
        Err(_) => Err(Error::write(
            FileFormat::Xls,
            LeafError::Core(litchi_core::Error::from(std::io::Error::other(
                "the sheet feature edit refused the converted workbook",
            ))),
        )),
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
enum Book {
    Internal,
    External {
        model: u32,
        sheets: Vec<String>,
        names: Vec<String>,
    },
    AddIn {
        names: Vec<String>,
    },
}

/// The workbook-wide link tables formulas are encoded against.
struct Links<'a> {
    workbook: &'a Workbook,
    books: Vec<Book>,
    xti: Vec<(u16, i16, i16)>,
    /// NAME records: model names first, then `_xlfn.` function names.
    names: Vec<NameRecord>,
    /// The sheet whose formula is being encoded.
    current_sheet: Option<usize>,
}

struct NameRecord {
    name: String,
    builtin: Option<u8>,
    scope: Option<usize>,
    hidden: bool,
    function: bool,
    comment: Option<String>,
    tokens: biff8::Encoded,
}

impl Links<'_> {
    fn book_index(&mut self, book: Book) -> u16 {
        let position = self.books.iter().position(|held| match (held, &book) {
            (Book::External { model: a, .. }, Book::External { model: b, .. }) => a == b,
            (Book::AddIn { .. }, Book::AddIn { .. }) => true,
            (Book::Internal, Book::Internal) => true,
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
        self.workbook
            .sheet_index(name)
            .and_then(|index| i16::try_from(index).ok())
    }

    fn external_sheet(&mut self, book: u16, sheet: &str) -> i16 {
        let Some(Book::External { sheets, .. }) = self.books.get_mut(usize::from(book)) else {
            return -2;
        };
        let index = sheets
            .iter()
            .position(|held| held == sheet)
            .unwrap_or_else(|| {
                sheets.push(sheet.to_owned());
                sheets.len() - 1
            });
        i16::try_from(index).unwrap_or(-2)
    }

    fn external_book(&mut self, model: u32) -> Option<u16> {
        let book = self
            .workbook
            .external_books
            .get(usize::try_from(model).ok()?.checked_sub(1)?)?;
        Some(self.book_index(Book::External {
            model,
            sheets: book.sheets.clone(),
            names: book.names.clone(),
        }))
    }
}

impl EncodeContext for Links<'_> {
    fn ixti(&mut self, scope: &SheetScope) -> Option<u16> {
        match scope {
            SheetScope::Local => None,
            SheetScope::Sheet(name) => {
                let sheet = self.sheet(name)?;
                let internal = self.book_index(Book::Internal);
                Some(self.xti((internal, sheet, sheet)))
            },
            SheetScope::Span(first, last) => {
                let (first, last) = (self.sheet(first)?, self.sheet(last)?);
                let internal = self.book_index(Book::Internal);
                Some(self.xti((internal, first, last)))
            },
            SheetScope::Deleted => {
                let internal = self.book_index(Book::Internal);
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
            SheetScope::Local => {
                let scoped = self.current_sheet.and_then(|sheet| {
                    self.names.iter().position(|record| {
                        record.scope == Some(sheet) && record.name.eq_ignore_ascii_case(&name.name)
                    })
                });
                let global = || {
                    self.names.iter().position(|record| {
                        record.scope.is_none() && record.name.eq_ignore_ascii_case(&name.name)
                    })
                };
                let index = scoped.or_else(global)?;
                Some(NameToken::Name(u16_of(index + 1)))
            },
            SheetScope::Sheet(sheet) => {
                let sheet_index = self.workbook.sheet_index(sheet)?;
                let index = self.names.iter().position(|record| {
                    record.scope == Some(sheet_index)
                        && record.name.eq_ignore_ascii_case(&name.name)
                })?;
                let ixti = self.ixti(&name.scope)?;
                Some(NameToken::NameX(ixti, u16_of(index + 1)))
            },
            SheetScope::External { book, .. } => {
                let book_index = self.external_book(*book)?;
                let Some(Book::External { names, .. }) =
                    self.books.get_mut(usize::from(book_index))
                else {
                    return None;
                };
                let index = names
                    .iter()
                    .position(|held| *held == name.name)
                    .unwrap_or_else(|| {
                        names.push(name.name.clone());
                        names.len() - 1
                    });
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
                if let Some(index) = self
                    .names
                    .iter()
                    .position(|record| record.name.eq_ignore_ascii_case(&name.name))
                {
                    return Some(NameToken::Name(u16_of(index + 1)));
                }
                return self.add_in(&name.name);
            },
            Function::Custom(name) => return self.name(name),
        };
        let bare = name.strip_prefix("_xlfn.").unwrap_or(&name).to_owned();
        let analysis = functions::BIFF12_ONLY
            .iter()
            .any(|entry| entry.name == bare && entry.index < 480);
        if analysis && !name.starts_with("_xlfn.") {
            return self.add_in(&bare);
        }
        if !name.starts_with("_xlfn.") && functions::biff12_by_name(&bare).is_none() {
            // An unknown function name: an add-in call.
            return self.add_in(&name);
        }
        let future = format!("_xlfn.{bare}");
        let index = self
            .names
            .iter()
            .position(|record| record.scope.is_none() && record.name == future)
            .unwrap_or_else(|| {
                self.names.push(NameRecord {
                    name: future,
                    builtin: None,
                    scope: None,
                    hidden: true,
                    function: true,
                    comment: None,
                    tokens: biff8::Encoded {
                        rgce: vec![0x1C, ErrorValue::Name.code()],
                        extra: Vec::new(),
                    },
                });
                self.names.len() - 1
            });
        Some(NameToken::Name(u16_of(index + 1)))
    }
}

impl Links<'_> {
    fn add_in(&mut self, name: &str) -> Option<NameToken> {
        let book = self.book_index(Book::AddIn { names: Vec::new() });
        let Some(Book::AddIn { names }) = self.books.get_mut(usize::from(book)) else {
            return None;
        };
        let index = names
            .iter()
            .position(|held| held == name)
            .unwrap_or_else(|| {
                names.push(name.to_owned());
                names.len() - 1
            });
        let ixti = self.xti((book, -2, -2));
        Some(NameToken::NameX(ixti, u16_of(index + 1)))
    }
}

/// One encoded cell formula.
struct EncodedFormula {
    tokens: biff8::Encoded,
}

/// The XF index layout of the written file.
struct XfLayout {
    /// BIFF XF index of each model style XF.
    style: Vec<u16>,
    /// BIFF XF index of each model cell XF.
    cell: Vec<u16>,
    /// The records in BIFF order: (model XF, is style).
    order: Vec<(Xf, bool)>,
}

struct Writer<'a, 'r, 'o> {
    workbook: &'a Workbook,
    recorder: &'r mut Recorder<'o>,
    links: Links<'a>,
    /// Encoded formulas per sheet, by (row, column).
    formulas: Vec<HashMap<(u32, u32), EncodedFormula>>,
    xfs: XfLayout,
    /// BIFF palette (56 colours) and whether it differs from the default.
    palette: Vec<RGBColor>,
    custom_palette: bool,
    /// Shared strings and their index.
    sst: Vec<RichText>,
    sst_index: HashMap<RichText, u32>,
    sst_total: u32,
    /// Font BIFF indices of model fonts.
    font_index: Vec<u16>,
    sheet_names: Vec<String>,
}

impl<'a, 'r, 'o> Writer<'a, 'r, 'o> {
    fn new(workbook: &'a Workbook, recorder: &'r mut Recorder<'o>) -> Result<Self> {
        let palette: Vec<RGBColor> = match &workbook.palette {
            Some(palette) if palette.len() == 56 => palette.clone(),
            _ => (8..64).filter_map(numfmt::default_color).collect(),
        };
        let mut writer = Self {
            workbook,
            recorder,
            links: Links {
                workbook,
                books: Vec::new(),
                xti: Vec::new(),
                names: Vec::new(),
                current_sheet: None,
            },
            formulas: Vec::new(),
            xfs: XfLayout {
                style: Vec::new(),
                cell: Vec::new(),
                order: Vec::new(),
            },
            custom_palette: workbook.palette.is_some(),
            palette,
            sst: Vec::new(),
            sst_index: HashMap::new(),
            sst_total: 0,
            font_index: Vec::new(),
            sheet_names: Vec::new(),
        };
        writer.sheet_names()?;
        writer.layout_xfs()?;
        writer.encode_names()?;
        writer.encode_formulas()?;
        Ok(writer)
    }

    /// Sheet names valid in BIFF8: at most 31 characters, unique.
    fn sheet_names(&mut self) -> Result<()> {
        for (index, sheet) in self.workbook.sheets.iter().enumerate() {
            let length = sheet.name.encode_utf16().count();
            let mut name: String = sheet.name.clone();
            if length > MAX_SHEET_NAME {
                self.recorder.degraded(
                    Category::SheetKinds,
                    Location::Sheet { sheet: index },
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::SheetNameLength,
                        value: length as u64,
                        maximum: MAX_SHEET_NAME as u64,
                    },
                )?;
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
        Ok(())
    }

    /// The palette index of a colour; `default` for automatic.
    fn color_index(&mut self, color: &Color, default: u16) -> Result<u16> {
        let rgb = match color {
            Color::Auto => return Ok(default),
            Color::Indexed(index) => {
                return Ok(match *index {
                    index @ 8..=63 => index,
                    index @ 0..=7 => index + 8,
                    64 | 0x7FFF => default,
                    index => index.min(0x7F),
                });
            },
            Color::Rgb(rgb) => *rgb,
            Color::Theme { slot, tint } => {
                let theme = self
                    .workbook
                    .theme_colors
                    .as_ref()
                    .and_then(|colors| colors.get(usize::from(*slot)).copied())
                    .or_else(|| {
                        numfmt::DEFAULT_THEME
                            .get(usize::from(*slot))
                            .map(|(r, g, b)| RGBColor::new(*r, *g, *b))
                    })
                    .unwrap_or(RGBColor::new(0, 0, 0));
                numfmt::apply_tint(theme, *tint)
            },
        };
        let Some((index, exact)) = nearest(rgb, &self.palette) else {
            return Ok(default);
        };
        if !exact {
            self.recorder.degraded(
                Category::CellStyles,
                Location::Document,
                Reason::PaletteMapped,
            )?;
        }
        Ok(u16_of(index + 8))
    }

    fn layout_xfs(&mut self) -> Result<()> {
        let styles = &self.workbook.styles;
        let mut order: Vec<(Xf, bool)> = Vec::new();
        let mut style = vec![0u16; styles.style_xfs.len()];
        #[allow(
            clippy::needless_range_loop,
            reason = "slots past the model's style formats are padding"
        )]
        for slot in 0..15 {
            let model = styles.style_xfs.get(slot).or(styles.style_xfs.first());
            let xf = model.cloned().unwrap_or(Xf {
                parent: None,
                ..Xf::default()
            });
            if slot < styles.style_xfs.len() {
                style[slot] = u16_of(order.len());
            }
            order.push((xf, true));
        }
        let mut cell = vec![15u16; styles.cell_xfs.len()];
        let available = MAX_XFS - 15 - styles.style_xfs.len().saturating_sub(15);
        for (index, xf) in styles.cell_xfs.iter().enumerate() {
            if index >= available {
                self.recorder.degraded(
                    Category::CellStyles,
                    Location::Document,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::CellFormats,
                        value: styles.cell_xfs.len() as u64,
                        maximum: available as u64,
                    },
                )?;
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
        Ok(())
    }

    fn encode_names(&mut self) -> Result<()> {
        // Every model name gets a NAME record first, so formulas can refer
        // to names defined later in the list.
        for name in &self.workbook.names {
            self.links.names.push(NameRecord {
                name: name.name.clone(),
                builtin: name.builtin.map(|builtin| builtin.code()),
                scope: match name.scope {
                    NameScope::Workbook => None,
                    NameScope::Sheet(sheet) => Some(sheet),
                },
                hidden: name.hidden,
                function: name.function,
                comment: name.comment.clone(),
                tokens: biff8::Encoded::default(),
            });
        }
        for (index, name) in self.workbook.names.iter().enumerate() {
            let Some(formula) = &name.formula else {
                continue;
            };
            self.links.current_sheet = match name.scope {
                NameScope::Workbook => None,
                NameScope::Sheet(sheet) => Some(sheet),
            };
            let localized = localize_names(formula, &self.links);
            match biff8::encode(&localized, Root::Name, &mut self.links) {
                Ok(tokens) => self.links.names[index].tokens = tokens,
                Err(error) => {
                    self.recorder.dropped(
                        Category::DefinedNames,
                        Location::DefinedName { index },
                        encode_reason(error),
                    )?;
                    self.links.names[index].tokens = biff8::Encoded {
                        rgce: vec![0x1C, ErrorValue::Ref.code()],
                        extra: Vec::new(),
                    };
                },
            }
        }
        Ok(())
    }

    fn encode_formulas(&mut self) -> Result<()> {
        for (sheet_index, sheet) in self.workbook.sheets.iter().enumerate() {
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
                let localized = localize_names(&formula.expr, &self.links);
                match biff8::encode(&localized, root, &mut self.links) {
                    Ok(tokens) => {
                        encoded.insert((cell.row, cell.column), EncodedFormula { tokens });
                    },
                    Err(error) => {
                        self.recorder.degraded(
                            Category::Formulas,
                            Location::Cell {
                                sheet: sheet_index,
                                row: cell.row,
                                column: cell.column,
                            },
                            encode_reason(error),
                        )?;
                    },
                }
            }
            self.formulas.push(encoded);
        }
        Ok(())
    }

    /// Encodes the validations and conditional formats of every sheet.
    fn features(&mut self) -> Result<Vec<SheetFeatures>> {
        use crate::sheet::model::{CfRule, DvKind};
        use litchi_xls::sheet_features::edit::{Format, FormatRule, Validation};
        let workbook = self.workbook;
        let mut out = Vec::new();
        for (index, sheet) in workbook.sheets.iter().enumerate() {
            let mut features = SheetFeatures::default();
            self.links.current_sheet = Some(index);
            let location = Location::Sheet { sheet: index };
            for (position, validation) in sheet.validations.iter().enumerate() {
                let list = validation.kind == DvKind::List
                    && matches!(validation.formula1, Some(Expr::Text(_)));
                let root = if validation.kind == DvKind::List {
                    Root::Name
                } else {
                    Root::Cell
                };
                let encode = |links: &mut Links<'_>,
                              formula: &Option<Expr>|
                 -> std::result::Result<Vec<u8>, EncodeError> {
                    match formula {
                        None => Ok(Vec::new()),
                        Some(Expr::Text(items)) if list => {
                            let joined = items.replace(',', "\0");
                            biff8::encode(&Expr::Text(joined), Root::Cell, links)
                                .map(|encoded| encoded.rgce)
                        },
                        Some(formula) => biff8::encode(formula, root, links).and_then(|encoded| {
                            if encoded.extra.is_empty() {
                                Ok(encoded.rgce)
                            } else {
                                Err(EncodeError::Reference)
                            }
                        }),
                    }
                };
                let formulas = encode(&mut self.links, &validation.formula1).and_then(|first| {
                    encode(&mut self.links, &validation.formula2).map(|second| (first, second))
                });
                let Ok((formula1, formula2)) = formulas else {
                    self.recorder.dropped(
                        Category::DataValidation,
                        location,
                        Reason::FormulaNotTranslatable,
                    )?;
                    continue;
                };
                features.validations.push((
                    position,
                    Validation {
                        ranges: validation.ranges.iter().map(area).collect(),
                        kind: validation.kind.code(),
                        operator: validation.operator.code(),
                        error_style: validation.error_style,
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
                    },
                ));
            }
            for (position, format) in sheet.conditional_formats.iter().enumerate() {
                let encode = |links: &mut Links<'_>, formula: &Expr| {
                    biff8::encode(formula, Root::Cell, links).and_then(|encoded| {
                        if encoded.extra.is_empty() {
                            Ok(encoded.rgce)
                        } else {
                            Err(EncodeError::Reference)
                        }
                    })
                };
                let rule = match &format.rule {
                    CfRule::CellIs { operator, formulas } => {
                        let first = formulas
                            .first()
                            .map(|formula| encode(&mut self.links, formula))
                            .transpose();
                        let second = formulas
                            .get(1)
                            .map(|formula| encode(&mut self.links, formula))
                            .transpose();
                        match (first, second) {
                            (Ok(first), Ok(second)) => Some(FormatRule::CellIs {
                                operator: operator.code() + 1,
                                formulas: [first.unwrap_or_default(), second.unwrap_or_default()],
                            }),
                            _ => None,
                        }
                    },
                    CfRule::Expression(formula) => encode(&mut self.links, formula)
                        .ok()
                        .map(FormatRule::Expression),
                    CfRule::Top { top, percent, rank } => Some(FormatRule::TopN {
                        top: *top,
                        percent: *percent,
                        rank: *rank,
                    }),
                };
                let Some(rule) = rule else {
                    self.recorder.dropped(
                        Category::ConditionalFormatting,
                        location,
                        Reason::FormulaNotTranslatable,
                    )?;
                    continue;
                };
                let style = self.dxf_style(&format.style)?;
                features.formats.push((
                    position,
                    Format {
                        ranges: format.ranges.iter().map(area).collect(),
                        rule,
                        style,
                        stop_if_true: format.stop_if_true,
                    },
                ));
            }
            out.push(features);
        }
        Ok(out)
    }

    fn dxf_style(
        &mut self,
        dxf: &crate::sheet::model::Dxf,
    ) -> Result<litchi_xls::sheet_features::edit::Style> {
        let mut style = litchi_xls::sheet_features::edit::Style {
            bold: dxf.bold,
            italic: dxf.italic,
            strike: dxf.strike,
            underline: dxf.underline.map(|underline| match underline {
                crate::sheet::model::Underline::None => 0,
                crate::sheet::model::Underline::Double
                | crate::sheet::model::Underline::DoubleAccounting => 2,
                _ => 1,
            }),
            ..litchi_xls::sheet_features::edit::Style::default()
        };
        if let Some(color) = &dxf.font_color {
            style.font_color = Some(self.color_index(color, 0x7FFF)?);
        }
        if let Some(fill) = &dxf.fill {
            let color = if fill.pattern == crate::sheet::model::Pattern::Solid {
                &fill.foreground
            } else {
                &fill.background
            };
            style.fill = u8::try_from(self.color_index(color, 0x41)?).ok();
        }
        if dxf.border.is_some() || dxf.number_format.is_some() {
            self.recorder.degraded(
                Category::ConditionalFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
        Ok(style)
    }

    fn workbook_stream(&mut self) -> Result<Vec<u8>> {
        // Shared strings are collected while the sheets are written, so the
        // sheets go into a buffer first and the globals follow.
        let mut sheets: Vec<Vec<u8>> = Vec::new();
        for index in 0..self.workbook.sheets.len() {
            sheets.push(self.sheet_stream(index)?);
        }
        let mut globals = Records::default();
        let boundsheet_offsets = self.globals(&mut globals)?;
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
        Ok(stream)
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
    fn globals(&mut self, records: &mut Records) -> Result<Vec<usize>> {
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
        for index in 0..self.workbook.sheets.len() {
            tab_ids.extend_from_slice(&u16_of(index + 1).to_le_bytes());
        }
        records.push(0x013D, &tab_ids);
        records.push(0x009C, &14_u16.to_le_bytes());
        let protection = &self.workbook.protection;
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
            .workbook
            .sheets
            .iter()
            .enumerate()
            .filter(|(index, sheet)| sheet.view.selected || *index == self.workbook.active_sheet)
            .count()
            .max(1);
        window.extend_from_slice(&u16_of(self.workbook.active_sheet).to_le_bytes());
        window.extend_from_slice(&u16_of(self.workbook.first_visible_sheet).to_le_bytes());
        window.extend_from_slice(&u16_of(selected).to_le_bytes());
        window.extend_from_slice(&600_u16.to_le_bytes());
        records.push(0x003D, &window);
        records.push(0x0040, &[0, 0]);
        records.push(0x008D, &[0, 0]);
        records.push(0x0022, &u16::from(self.workbook.date1904).to_le_bytes());
        records.push(0x000E, &1_u16.to_le_bytes());
        records.push(0x01B7, &[0, 0]);
        records.push(0x00DA, &[0, 0]);
        self.fonts(records)?;
        self.formats(records)?;
        self.xf_records(records)?;
        self.style_records(records);
        if self.custom_palette {
            let mut payload = Vec::with_capacity(2 + 56 * 4);
            payload.extend_from_slice(&56_u16.to_le_bytes());
            for color in &self.palette {
                payload.extend_from_slice(&[color.r, color.g, color.b, 0]);
            }
            records.push(0x0092, &payload);
        }
        records.push(0x0160, &1_u16.to_le_bytes());
        let mut offsets = Vec::new();
        for (index, sheet) in self.workbook.sheets.iter().enumerate() {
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
        Ok(offsets)
    }

    fn fonts(&mut self, records: &mut Records) -> Result<()> {
        let fonts = &self.workbook.styles.fonts;
        let mut index_of = Vec::with_capacity(fonts.len());
        let default_font = fonts.first().cloned().unwrap_or_default();
        let total = fonts.len().max(4);
        for (written, position) in (0..total).enumerate() {
            if position >= MAX_FONTS {
                self.recorder.degraded(
                    Category::Fonts,
                    Location::Document,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::Fonts,
                        value: fonts.len() as u64,
                        maximum: MAX_FONTS as u64,
                    },
                )?;
                break;
            }
            let font = fonts.get(position).unwrap_or(&default_font).clone();
            let color = self.color_index(&font.color, 0x7FFF)?;
            let mut payload = Vec::new();
            payload.extend_from_slice(&font.height.max(20).to_le_bytes());
            let mut flags = 0u16;
            if font.italic {
                flags |= 0x0002;
            }
            if font.strike {
                flags |= 0x0008;
            }
            if font.outline {
                flags |= 0x0010;
            }
            if font.shadow {
                flags |= 0x0020;
            }
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.extend_from_slice(&color.to_le_bytes());
            payload.extend_from_slice(&(if font.bold { 700_u16 } else { 400 }).to_le_bytes());
            let script: u16 = match font.script {
                crate::sheet::model::Script::Baseline => 0,
                crate::sheet::model::Script::Superscript => 1,
                crate::sheet::model::Script::Subscript => 2,
            };
            payload.extend_from_slice(&script.to_le_bytes());
            payload.push(match font.underline {
                crate::sheet::model::Underline::None => 0x00,
                crate::sheet::model::Underline::Single => 0x01,
                crate::sheet::model::Underline::Double => 0x02,
                crate::sheet::model::Underline::SingleAccounting => 0x21,
                crate::sheet::model::Underline::DoubleAccounting => 0x22,
            });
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
        Ok(())
    }

    fn formats(&mut self, records: &mut Records) -> Result<()> {
        let mut count = 0usize;
        for (id, code) in &self.workbook.styles.number_formats {
            if numfmt::is_builtin_id(*id) && numfmt::builtin(*id) == Some(code.as_str()) {
                continue;
            }
            count += 1;
            if count > 200 {
                self.recorder.degraded(
                    Category::NumberFormats,
                    Location::Document,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::NumberFormats,
                        value: self.workbook.styles.number_formats.len() as u64,
                        maximum: 200,
                    },
                )?;
                break;
            }
            let mut payload = Vec::new();
            payload.extend_from_slice(&id.to_le_bytes());
            unicode_string(&mut payload, &truncate_units(code, 255));
            records.push(0x041E, &payload);
        }
        Ok(())
    }

    fn xf_records(&mut self, records: &mut Records) -> Result<()> {
        let order = self.xfs.order.clone();
        for (xf, is_style) in &order {
            let payload = self.xf_payload(xf, *is_style)?;
            records.push(0x00E0, &payload);
        }
        Ok(())
    }

    fn xf_payload(&mut self, xf: &Xf, is_style: bool) -> Result<Vec<u8>> {
        let styles: &Styles = &self.workbook.styles;
        let font = self.font_index.get(xf.font as usize).copied().unwrap_or(0);
        let fill = styles
            .fills
            .get(xf.fill as usize)
            .cloned()
            .unwrap_or_default();
        let border: Border = styles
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
        let mut align = alignment.horizontal.code() & 0x07;
        if alignment.wrap {
            align |= 0x08;
        }
        align |= (alignment.vertical.code() & 0x07) << 4;
        payload.push(align);
        payload.push(alignment.rotation);
        let mut indent = alignment.indent.min(15) & 0x0F;
        if alignment.shrink {
            indent |= 0x10;
        }
        indent |= (alignment.reading_order & 0x03) << 6;
        payload.push(indent);
        payload.push(if is_style { 0x00 } else { 0xFC });
        let line = |style: LineStyle| u32::from(style.code() & 0x0F);
        let left = self.color_index(&border.left.color, 0x40)?;
        let right = self.color_index(&border.right.color, 0x40)?;
        let top = self.color_index(&border.top.color, 0x40)?;
        let bottom = self.color_index(&border.bottom.color, 0x40)?;
        let diagonal = self.color_index(&border.diagonal.color, 0x40)?;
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
        if fill.gradient {
            self.recorder.degraded(
                Category::CellStyles,
                Location::Document,
                Reason::Approximated,
            )?;
        }
        let pattern = u32::from(fill.pattern.code() & 0x3F);
        second |= pattern << 26;
        payload.extend_from_slice(&second.to_le_bytes());
        let (fore, back) = if pattern == 0 {
            (0x40, 0x41)
        } else {
            (
                self.color_index(&fill.foreground, 0x40)?,
                self.color_index(&fill.background, 0x41)?,
            )
        };
        let colors = (fore & 0x7F) | (back & 0x7F) << 7;
        payload.extend_from_slice(&colors.to_le_bytes());
        Ok(payload)
    }

    fn style_records(&self, records: &mut Records) {
        let mut normal_written = false;
        for style in &self.workbook.styles.cell_styles {
            let xf = self.xfs.style.get(style.xf as usize).copied().unwrap_or(0) & 0x0FFF;
            let mut payload = Vec::new();
            match style.builtin {
                Some((id, level)) => {
                    if id == 0 {
                        if normal_written {
                            continue;
                        }
                        normal_written = true;
                    }
                    payload.extend_from_slice(&(xf | 0x8000).to_le_bytes());
                    payload.push(id);
                    payload.push(if id == 1 || id == 2 { level } else { 0xFF });
                },
                None => {
                    payload.extend_from_slice(&xf.to_le_bytes());
                    unicode_string(&mut payload, &truncate_units(&style.name, 255));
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
        for book in &self.links.books {
            match book {
                Book::Internal => {
                    let mut payload = Vec::new();
                    payload.extend_from_slice(&u16_of(self.workbook.sheets.len()).to_le_bytes());
                    payload.extend_from_slice(&0x0401_u16.to_le_bytes());
                    records.push(0x01AE, &payload);
                },
                Book::AddIn { names } => {
                    records.push(0x01AE, &[0x01, 0x00, 0x01, 0x3A]);
                    for name in names {
                        let mut payload = vec![0, 0, 0, 0, 0, 0];
                        short_string(&mut payload, name);
                        payload.extend_from_slice(&[0x02, 0x00, 0x1C, 0x17]);
                        records.push(0x0023, &payload);
                    }
                },
                Book::External {
                    model,
                    sheets,
                    names,
                } => {
                    let target = self
                        .workbook
                        .external_books
                        .get(usize::try_from(*model).unwrap_or(1).saturating_sub(1))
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
                    for name in names {
                        let mut payload = vec![0, 0, 0, 0, 0, 0];
                        short_string(&mut payload, name);
                        payload.extend_from_slice(&[0x02, 0x00, 0x1C, 0x17]);
                        records.push(0x0023, &payload);
                    }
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
            let _ = &record.comment;
            records.push(0x0018, &payload);
        }
    }

    fn string_index(&mut self, text: &RichText) -> u32 {
        self.sst_total += 1;
        if let Some(index) = self.sst_index.get(text) {
            return *index;
        }
        let index = u32::try_from(self.sst.len()).unwrap_or(u32::MAX);
        self.sst.push(text.clone());
        self.sst_index.insert(text.clone(), index);
        index
    }

    /// SST with CONTINUE records split at string or character boundaries,
    /// then EXTSST.
    fn sst_records(&self, records: &mut Records) {
        let mut chunks: Vec<Vec<u8>> = vec![Vec::new()];
        let mut current = Vec::new();
        current.extend_from_slice(&self.sst_total.to_le_bytes());
        current.extend_from_slice(&u32::try_from(self.sst.len()).unwrap_or(0).to_le_bytes());
        let mut offsets: Vec<(u32, u16)> = Vec::new();
        for (index, text) in self.sst.iter().enumerate() {
            let units: Vec<u16> = text.text.encode_utf16().collect();
            let wide = units.iter().any(|unit| *unit > 0xFF);
            let runs: Vec<(u16, u16)> = text
                .runs
                .iter()
                .filter(|run| (run.start as usize) < units.len())
                .map(|run| {
                    let font = self.font_index.get(run.font as usize).copied().unwrap_or(0);
                    (u16::try_from(run.start).unwrap_or(0), font)
                })
                .collect();
            let mut header = Vec::new();
            header.extend_from_slice(&u16_of(units.len()).to_le_bytes());
            let mut flags = u8::from(wide);
            if !runs.is_empty() {
                flags |= 0x08;
            }
            header.push(flags);
            if !runs.is_empty() {
                header.extend_from_slice(&u16_of(runs.len()).to_le_bytes());
            }
            // A string header never splits across records.
            if current.len() + header.len() + 1 > MAX_RECORD {
                if let Some(last) = chunks.last_mut() {
                    last.extend_from_slice(&current);
                }
                current = Vec::new();
                chunks.push(Vec::new());
            }
            if index % 8 == 0 {
                offsets.push((0, 0));
            }
            current.extend_from_slice(&header);
            let width = if wide { 2 } else { 1 };
            let mut remaining: &[u16] = &units;
            while !remaining.is_empty() {
                let room = (MAX_RECORD - current.len()) / width;
                if room == 0 {
                    if let Some(last) = chunks.last_mut() {
                        last.extend_from_slice(&current);
                    }
                    current = vec![u8::from(wide)];
                    chunks.push(Vec::new());
                    continue;
                }
                let (now, later) = remaining.split_at(room.min(remaining.len()));
                for unit in now {
                    if wide {
                        current.extend_from_slice(&unit.to_le_bytes());
                    } else {
                        current.push(u8::try_from(*unit).unwrap_or(b'?'));
                    }
                }
                remaining = later;
            }
            for (start, font) in runs {
                if current.len() + 4 > MAX_RECORD {
                    if let Some(last) = chunks.last_mut() {
                        last.extend_from_slice(&current);
                    }
                    current = Vec::new();
                    chunks.push(Vec::new());
                }
                current.extend_from_slice(&start.to_le_bytes());
                current.extend_from_slice(&font.to_le_bytes());
            }
        }
        if let Some(last) = chunks.last_mut() {
            last.extend_from_slice(&current);
        }
        for (index, chunk) in chunks.iter().enumerate() {
            records.header(if index == 0 { 0x00FC } else { 0x003C }, chunk.len());
            records.data.extend_from_slice(chunk);
        }
        let mut payload = Vec::new();
        payload.extend_from_slice(&8_u16.to_le_bytes());
        for _ in &offsets {
            payload.extend_from_slice(&[0; 8]);
        }
        records.push(0x00FF, &payload);
    }

    fn cell_xf(&self, xf: u32) -> u16 {
        self.xfs.cell.get(xf as usize).copied().unwrap_or(15)
    }

    #[allow(
        clippy::too_many_lines,
        reason = "one worksheet substream in record order"
    )]
    fn sheet_stream(&mut self, index: usize) -> Result<Vec<u8>> {
        let workbook = self.workbook;
        let sheet: &Sheet = &workbook.sheets[index];
        let mut records = Records::default();
        Self::bof(&mut records, 0x0010);
        if sheet.kind != SheetKind::Worksheet {
            self.recorder.degraded(
                Category::SheetKinds,
                Location::Sheet { sheet: index },
                Reason::NotYetSupported,
            )?;
        }
        records.push(0x000D, &1_u16.to_le_bytes());
        records.push(0x000C, &100_u16.to_le_bytes());
        records.push(0x000F, &1_u16.to_le_bytes());
        records.push(0x0011, &0_u16.to_le_bytes());
        records.push(0x0010, &0.001_f64.to_le_bytes());
        records.push(0x005F, &1_u16.to_le_bytes());
        let setup = &sheet.page_setup;
        records.push(0x002A, &u16::from(setup.print_headings).to_le_bytes());
        records.push(0x002B, &u16::from(setup.print_gridlines).to_le_bytes());
        records.push(0x0082, &1_u16.to_le_bytes());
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
        let mut guts = Vec::new();
        let gutter = |levels: u8| {
            if levels == 0 {
                0u16
            } else {
                13 * u16::from(levels) + 16
            }
        };
        guts.extend_from_slice(&gutter(row_levels).to_le_bytes());
        guts.extend_from_slice(&gutter(column_levels).to_le_bytes());
        guts.extend_from_slice(
            &u16::from(if row_levels > 0 { row_levels + 1 } else { 0 }).to_le_bytes(),
        );
        guts.extend_from_slice(
            &u16::from(if column_levels > 0 {
                column_levels + 1
            } else {
                0
            })
            .to_le_bytes(),
        );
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
        if setup.fit_to_page {
            wsbool |= 0x0100;
        }
        records.push(0x0081, &wsbool.to_le_bytes());
        self.page_records(&mut records, sheet);
        let protection = &sheet.protection;
        if protection.protected {
            records.push(0x0012, &1_u16.to_le_bytes());
            records.push(0x0063, &u16::from(protection.objects).to_le_bytes());
            records.push(0x00DD, &u16::from(protection.scenarios).to_le_bytes());
            if let Some(hash) = protection.password_hash.filter(|hash| *hash != 0) {
                records.push(0x0013, &hash.to_le_bytes());
            }
        }
        let default_width = sheet
            .default_column_width
            .unwrap_or(8.0)
            .round()
            .clamp(0.0, 255.0) as u16;
        records.push(0x0055, &default_width.to_le_bytes());
        for column in &sheet.columns {
            if column.first > MAX_COLUMN {
                self.recorder.dropped(
                    Category::Dimensions,
                    Location::Column {
                        sheet: index,
                        column: column.first,
                    },
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::Columns,
                        value: u64::from(column.first) + 1,
                        maximum: u64::from(MAX_COLUMN) + 1,
                    },
                )?;
                continue;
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
        // Cells within the BIFF8 grid.
        let mut dropped_cells = 0u64;
        let mut largest = (0u32, 0u32);
        let cells: Vec<&Cell> = sheet
            .cells
            .iter()
            .filter(|cell| {
                let inside = cell.row <= MAX_ROW && cell.column <= MAX_COLUMN;
                if !inside {
                    dropped_cells += 1;
                    largest = (largest.0.max(cell.row), largest.1.max(cell.column));
                }
                inside
            })
            .collect();
        if dropped_cells > 0 {
            let (limit, value, maximum) = if largest.0 > MAX_ROW {
                (
                    TargetLimit::Rows,
                    u64::from(largest.0) + 1,
                    u64::from(MAX_ROW) + 1,
                )
            } else {
                (
                    TargetLimit::Columns,
                    u64::from(largest.1) + 1,
                    u64::from(MAX_COLUMN) + 1,
                )
            };
            self.recorder.dropped(
                Category::Cells,
                Location::Sheet { sheet: index },
                Reason::ExceedsTargetLimit {
                    limit,
                    value,
                    maximum,
                },
            )?;
        }
        let mut dimensions = Vec::new();
        let (first_row, last_row, first_column, last_column) = match (cells.first(), cells.last()) {
            (Some(first), Some(last)) => (
                first.row,
                last.row,
                cells.iter().map(|cell| cell.column).min().unwrap_or(0),
                cells.iter().map(|cell| cell.column).max().unwrap_or(0),
            ),
            _ => (0, 0, 0, 0),
        };
        let empty = cells.is_empty();
        dimensions.extend_from_slice(&first_row.to_le_bytes());
        dimensions.extend_from_slice(&(if empty { 0 } else { last_row + 1 }).to_le_bytes());
        dimensions.extend_from_slice(&u16_of(first_column as usize).to_le_bytes());
        dimensions.extend_from_slice(
            &u16_of(if empty { 0 } else { last_column as usize + 1 }).to_le_bytes(),
        );
        dimensions.extend_from_slice(&[0, 0]);
        records.push(0x0200, &dimensions);
        self.rows_and_cells(&mut records, index, sheet, &cells)?;
        self.view_records(&mut records, index, sheet);
        if let Some(color) = sheet.tab_color {
            let icv = self.color_index(&color, 0x7F)?;
            let mut payload = Vec::new();
            payload.extend_from_slice(&0x0862_u16.to_le_bytes());
            payload.extend_from_slice(&[0; 10]);
            payload.extend_from_slice(&0x14_u32.to_le_bytes());
            payload.extend_from_slice(&u32::from(icv & 0x7F).to_le_bytes());
            records.push(0x0862, &payload);
        }
        let location = Location::Sheet { sheet: index };
        if !sheet.hyperlinks.is_empty() {
            self.recorder
                .dropped(Category::Hyperlinks, location, Reason::NotYetSupported)?;
        }
        if !sheet.comments.is_empty() {
            self.recorder
                .dropped(Category::Comments, location, Reason::NotYetSupported)?;
        }
        if sheet.autofilter.is_some() {
            self.recorder
                .dropped(Category::AutoFilters, location, Reason::NotYetSupported)?;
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
            self.recorder.dropped(
                Category::Merges,
                Location::Sheet { sheet: index },
                Reason::ExceedsTargetLimit {
                    limit: TargetLimit::Rows,
                    value: u64::from(MAX_ROW) + 2,
                    maximum: u64::from(MAX_ROW) + 1,
                },
            )?;
        } else {
            self.recorder
                .converted(Category::Merges, merges.len() as u64);
        }
        records.push(0x000A, &[]);
        Ok(records.data)
    }

    fn page_records(&mut self, records: &mut Records, sheet: &Sheet) {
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
        if let Some([left, right, top, bottom, header, footer]) = setup.margins {
            records.push(0x0026, &left.to_le_bytes());
            records.push(0x0027, &right.to_le_bytes());
            records.push(0x0028, &top.to_le_bytes());
            records.push(0x0029, &bottom.to_le_bytes());
            let mut payload = Vec::new();
            payload.extend_from_slice(&setup.paper_size.unwrap_or(0).to_le_bytes());
            payload.extend_from_slice(&setup.scale.unwrap_or(100).to_le_bytes());
            payload.extend_from_slice(&1_u16.to_le_bytes());
            payload.extend_from_slice(&setup.fit_width.unwrap_or(1).to_le_bytes());
            payload.extend_from_slice(&setup.fit_height.unwrap_or(1).to_le_bytes());
            let mut flags = 0u16;
            match setup.landscape {
                Some(true) => {},
                Some(false) => flags |= 0x0002,
                None => flags |= 0x0002 | 0x0004,
            }
            if setup.paper_size.is_none() && setup.scale.is_none() && setup.landscape.is_none() {
                flags |= 0x0004;
            }
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.extend_from_slice(&600_u16.to_le_bytes());
            payload.extend_from_slice(&600_u16.to_le_bytes());
            payload.extend_from_slice(&header.to_le_bytes());
            payload.extend_from_slice(&footer.to_le_bytes());
            payload.extend_from_slice(&1_u16.to_le_bytes());
            records.push(0x00A1, &payload);
        }
    }

    fn rows_and_cells(
        &mut self,
        records: &mut Records,
        sheet_index: usize,
        sheet: &Sheet,
        cells: &[&Cell],
    ) -> Result<()> {
        // Array formula ranges, for the PtgExp of their member cells.
        let arrays: Vec<Range> = cells
            .iter()
            .filter_map(
                |cell| match cell.formula.as_deref().map(|formula| &formula.kind) {
                    Some(FormulaKind::Array(range)) => Some(*range),
                    _ => None,
                },
            )
            .collect();
        let mut rows: Vec<u32> = cells.iter().map(|cell| cell.row).collect();
        rows.extend(sheet.rows.keys().copied().filter(|row| *row <= MAX_ROW));
        rows.sort_unstable();
        rows.dedup();
        let mut cell_position = 0usize;
        for block in rows.chunks(32) {
            for row in block {
                let row_cells: Vec<&&Cell> = cells
                    .iter()
                    .skip_while(|cell| cell.row < *row)
                    .take_while(|cell| cell.row == *row)
                    .collect();
                let info = sheet.rows.get(row).copied().unwrap_or_default();
                let mut payload = Vec::with_capacity(16);
                payload.extend_from_slice(&u16_of(*row as usize).to_le_bytes());
                let first = row_cells.first().map_or(0, |cell| cell.column);
                let last = row_cells.last().map_or(0, |cell| cell.column + 1);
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
                if cell.row > last_row {
                    break;
                }
                self.cell_record(records, sheet_index, cell, &arrays)?;
                cell_position += 1;
            }
        }
        self.recorder.converted(Category::Cells, cells.len() as u64);
        Ok(())
    }

    fn cell_record(
        &mut self,
        records: &mut Records,
        sheet_index: usize,
        cell: &Cell,
        arrays: &[Range],
    ) -> Result<()> {
        let xf = self.cell_xf(cell.xf);
        let mut head = Vec::with_capacity(6);
        head.extend_from_slice(&u16_of(cell.row as usize).to_le_bytes());
        head.extend_from_slice(&u16_of(cell.column as usize).to_le_bytes());
        head.extend_from_slice(&xf.to_le_bytes());
        let array = arrays
            .iter()
            .find(|range| range.contains(cell.row, cell.column))
            .copied();
        let encoded = self.formulas[sheet_index]
            .get(&(cell.row, cell.column))
            .map(|formula| formula.tokens.clone());
        let array_member = cell.formula.is_none() && array.is_some();
        if encoded.is_some() || array_member {
            return self.formula_record(records, sheet_index, cell, head, encoded, array);
        }
        match &cell.value {
            Value::Blank => records.push(0x0201, &head),
            Value::Number(number) => {
                let mut payload = head;
                if let Some(rk) = rk(*number) {
                    payload.extend_from_slice(&rk.to_le_bytes());
                    records.push(0x027E, &payload);
                } else {
                    payload.extend_from_slice(&number.to_le_bytes());
                    records.push(0x0203, &payload);
                }
            },
            Value::Text(index) => {
                let text = self.text(*index, sheet_index, cell)?;
                let isst = self.string_index(&text);
                let mut payload = head;
                payload.extend_from_slice(&isst.to_le_bytes());
                records.push(0x00FD, &payload);
            },
            Value::Bool(flag) => {
                let mut payload = head;
                payload.extend_from_slice(&[u8::from(*flag), 0]);
                records.push(0x0205, &payload);
            },
            Value::Error(error) => {
                let mut payload = head;
                payload.extend_from_slice(&[biff8_error(*error), 1]);
                records.push(0x0205, &payload);
            },
        }
        Ok(())
    }

    fn text(&mut self, index: u32, sheet: usize, cell: &Cell) -> Result<RichText> {
        let mut text = self
            .workbook
            .strings
            .get(index as usize)
            .cloned()
            .unwrap_or_default();
        let length = text.text.encode_utf16().count();
        if length > MAX_CELL_TEXT {
            self.recorder.degraded(
                Category::Cells,
                Location::Cell {
                    sheet,
                    row: cell.row,
                    column: cell.column,
                },
                Reason::ExceedsTargetLimit {
                    limit: TargetLimit::CellTextLength,
                    value: length as u64,
                    maximum: MAX_CELL_TEXT as u64,
                },
            )?;
            text.text = truncate_units(&text.text, MAX_CELL_TEXT);
            text.runs.retain(|run| (run.start as usize) < MAX_CELL_TEXT);
        }
        if text.phonetic.is_some() {
            text.phonetic = None;
            self.recorder.degraded(
                Category::Text,
                Location::Cell {
                    sheet,
                    row: cell.row,
                    column: cell.column,
                },
                Reason::NotYetSupported,
            )?;
        }
        Ok(text)
    }

    fn formula_record(
        &mut self,
        records: &mut Records,
        sheet_index: usize,
        cell: &Cell,
        head: Vec<u8>,
        encoded: Option<biff8::Encoded>,
        array: Option<Range>,
    ) -> Result<()> {
        let mut payload = head;
        let mut string = None;
        match &cell.value {
            Value::Number(number) => payload.extend_from_slice(&number.to_le_bytes()),
            Value::Text(index) => {
                let text = self.text(*index, sheet_index, cell)?;
                if text.text.is_empty() {
                    payload.extend_from_slice(&[3, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
                } else {
                    payload.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
                    string = Some(text.text);
                }
            },
            Value::Bool(flag) => {
                payload.extend_from_slice(&[1, 0, u8::from(*flag), 0, 0, 0, 0xFF, 0xFF])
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
        let (rgce, extra) = match (array, anchor_of_array) {
            (Some(range), _) => {
                let mut exp = vec![0x01];
                exp.extend_from_slice(&u16_of(range.first_row as usize).to_le_bytes());
                exp.extend_from_slice(&u16_of(range.first_column as usize).to_le_bytes());
                (exp, Vec::new())
            },
            (None, _) => {
                let tokens = encoded.clone().unwrap_or_default();
                (tokens.rgce, tokens.extra)
            },
        };
        payload.extend_from_slice(&0x0002_u16.to_le_bytes());
        payload.extend_from_slice(&[0, 0, 0, 0]);
        payload.extend_from_slice(&u16_of(rgce.len()).to_le_bytes());
        payload.extend_from_slice(&rgce);
        payload.extend_from_slice(&extra);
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
            unicode_string(&mut payload, &text);
            records.push(0x0207, &payload);
        }
        self.recorder.converted(Category::Formulas, 1);
        Ok(())
    }

    fn view_records(&mut self, records: &mut Records, index: usize, sheet: &Sheet) {
        let view = &sheet.view;
        let frozen = matches!(view.pane, Some(Pane::Frozen { rows, columns, .. }) if rows > 0 || columns > 0);
        let mut flags = 0x0020_u16 | 0x0080;
        if view.formulas {
            flags |= 0x0001;
        }
        if view.gridlines {
            flags |= 0x0002;
        }
        if view.headers {
            flags |= 0x0004;
        }
        if frozen {
            flags |= 0x0008 | 0x0100;
        }
        if view.zeros {
            flags |= 0x0010;
        }
        if view.right_to_left {
            flags |= 0x0040;
        }
        let selected = view.selected || index == self.workbook.active_sheet;
        if selected {
            flags |= 0x0200;
        }
        if index == self.workbook.active_sheet {
            flags |= 0x0400;
        }
        if view.page_layout_break {
            flags |= 0x0800;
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
            let mut payload = vec![active_pane];
            payload.extend_from_slice(&u16_of(row as usize).to_le_bytes());
            payload.extend_from_slice(&u16_of(column as usize).to_le_bytes());
            payload.extend_from_slice(&0_u16.to_le_bytes());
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

/// Names written without a qualifier refer to the formula's own sheet
/// scope first; nothing to rewrite for now, but function names spelled in
/// BIFF8 form are normalized.
fn localize_names(expr: &Expr, _links: &Links<'_>) -> Expr {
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

fn encode_reason(error: EncodeError) -> Reason {
    match error {
        EncodeError::Limit {
            limit,
            value,
            maximum,
        } => Reason::ExceedsTargetLimit {
            limit: match limit {
                biff8::FormulaLimit::Rows => TargetLimit::Rows,
                biff8::FormulaLimit::Columns => TargetLimit::Columns,
                biff8::FormulaLimit::FunctionArguments => TargetLimit::FunctionArguments,
                biff8::FormulaLimit::Nesting => TargetLimit::FormulaDepth,
                _ => TargetLimit::FormulaLength,
            },
            value,
            maximum,
        },
        EncodeError::Function => Reason::FunctionNotAvailable,
        EncodeError::Reference => Reason::ReferenceNotTranslatable,
    }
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
mod tests {
    use super::*;

    #[test]
    fn rk_encodes_exact_values_only() {
        assert_eq!(rk(1.0), Some(0x0000_0006));
        assert_eq!(rk(-1.0), Some(0xFFFF_FFFE));
        assert_eq!(rk(1.25), Some((125 << 2) | 0x03));
        assert!(rk(0.1).is_none() || rk(0.1) == Some((10 << 2) | 0x03));
        let decode = |rk: u32| {
            let value = if rk & 0x02 != 0 {
                f64::from((rk as i32) >> 2)
            } else {
                f64::from_bits(u64::from(rk & 0xFFFF_FFFC) << 32)
            };
            if rk & 0x01 != 0 { value / 100.0 } else { value }
        };
        for value in [0.0, 3.5, 1e10, -42.0, 123.45, 1.0 / 3.0, 65536.0] {
            if let Some(encoded) = rk(value) {
                assert_eq!(decode(encoded), value, "{value}");
            }
        }
    }

    #[test]
    fn virtual_paths_encode() {
        assert_eq!(encode_virtual_path("book.xlsx"), "\u{1}book.xlsx");
        assert_eq!(
            encode_virtual_path("C:\\a\\b.xls"),
            "\u{1}\u{1}Ca\u{3}b.xls"
        );
        assert_eq!(
            super::super::read::decode_virtual_path("\u{1}\u{1}Ca\u{3}b.xls"),
            "C:\\a\\b.xls"
        );
    }
}
