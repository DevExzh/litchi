//! Reads a `litchi_xls::Package` into the neutral model.

use std::collections::HashMap;

use litchi_core::RGBColor;
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xls::Package;
use litchi_xls::cell_style::CellStyleKind;
use litchi_xls::{NameBody, SupportingBook};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::biff8::{self, DecodeContext, DecodeError, NameTarget};
use crate::sheet::formula::{Function, NameRef, SheetScope, functions, text};
use crate::sheet::model::{
    Alignment, Border, Cell, CellStyle, Color, ColumnInfo, DefinedName, ExternalBook, Fill, Font,
    Formula, FormulaKind, HAlign, Line, LineStyle, NameScope, Pane, Pattern, Range, RichText,
    RowInfo, Run, Script, Sheet, SheetKind, SheetStorage, SheetView, Styles, Underline, VAlign,
    Value, Visibility, Workbook, Xf,
};
use litchi_core::FileFormat;

type Reader = litchi_xls::raw::Reader<std::io::Cursor<Vec<u8>>>;

// ODS carries the grid of a macro sheet as an ordinary table. The native
// writers handle kind conversion themselves when the reader retains a grid.
fn sheet_kind_finding(kind: SheetKind, target: FileFormat, has_grid: bool) -> bool {
    kind != SheetKind::Worksheet && (target == FileFormat::Ods || !has_grid)
}

pub(crate) struct ReadWorkbook {
    pub(crate) workbook: Workbook,
    pub(crate) storage: Vec<SheetStorage>,
    pub(crate) objects: litchi_xlsx::authoring::ObjectParts,
    pub(in crate::sheet) drawing_hosts: Vec<String>,
    /// Drawings keyed by their position in `drawing_hosts`, kept apart from
    /// the per-sheet settings in `objects`, which are keyed by source sheet.
    pub(in crate::sheet) drawing_objects: litchi_xlsx::authoring::ObjectParts,
    pub(crate) indexed_operands: Vec<(usize, String)>,
}

/// Reads `package` into a workbook.
pub(crate) fn read(
    package: &Package,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<ReadWorkbook> {
    read_with_drawings(package, target, recorder, false)
}

pub(in crate::sheet) fn read_with_drawings(
    package: &Package,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
    binary_drawings: bool,
) -> Result<ReadWorkbook> {
    let mut drawing_hosts = Vec::new();
    for record in package.legacy_content_omissions() {
        crate::sheet::upgrade::record_loss(record, recorder)?;
    }
    if target == FileFormat::Xlsb {
        for _ in 0..package.legacy_pivot_table_count() {
            recorder.dropped(
                Category::Pivots,
                Location::Document,
                Reason::PivotTable {
                    detail: "pre-BIFF8 PivotTable view and cache",
                },
            )?;
        }
    }
    let reader = package
        .reader_ref()
        .map_err(|error| Error::read(FileFormat::Xls, error))?;
    let mut workbook = Workbook::default();
    let mut parts = litchi_xlsx::authoring::ObjectParts::default();
    let mut drawing_parts = litchi_xlsx::authoring::ObjectParts::default();
    let tabs = reader.sheets();
    let sheet_names: Vec<String> = tabs.iter().map(|tab| tab.name().to_owned()).collect();
    let mut context = Context::new(reader, &sheet_names, target);
    if target == FileFormat::Xlsx {
        let links = reader.external_links();
        for (sup, source) in links.supporting_books().iter().enumerate() {
            let SupportingBook::ExternalWorkbook(book) = source else {
                continue;
            };
            let Some(index) = context.book_of[sup] else {
                continue;
            };
            let position = index as usize - 1;
            let names = links
                .external_names()
                .iter()
                .filter(|name| usize::from(name.supporting_book_index()) == sup);
            if super::external::publish(&mut parts, position, &context.books[position], book, names)
                .is_none()
            {
                context.book_of[sup] = None;
                recorder.dropped(
                    Category::ExternalLinks,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            }
        }
    }
    let indexed_operands = read_names(reader, &mut context, &mut workbook, recorder)?;

    workbook.date1904 = matches!(reader.date_system(), litchi_xls::DateSystem::Excel1904);
    if let Some(window) = reader.workbook_view().primary_window() {
        workbook.active_sheet = usize::from(window.active_sheet_index());
        workbook.first_visible_sheet = usize::from(window.first_visible_sheet_index());
    }
    let protection = reader.protection();
    workbook.protection.structure = protection.structure_protected();
    workbook.protection.windows = protection.windows_protected();
    let password = protection.password().raw();
    workbook.protection.password_hash = (password != 0).then_some(password);
    // An unreadable property-set stream costs only the properties it
    // supplies: the other stream's are carried.
    if let Some(stream) = package.unreadable_property_set() {
        recorder.unreadable_property_set(stream, false)?;
    }
    workbook.properties = package
        .readable_metadata()
        .map_err(|error| Error::read(FileFormat::Xls, error))?;
    workbook.properties.codepage = None;
    // The converted workbook is authored by litchi, not the source
    // application.
    workbook.properties.application = Some(litchi_core::producer::NAME.to_owned());

    let palette = reader.palette();
    if palette.is_custom() {
        workbook.palette = Some(
            palette
                .palette_colors()
                .iter()
                .map(|color| RGBColor::new(color.red(), color.green(), color.blue()))
                .collect(),
        );
    }
    let xf_map = read_styles(reader, &mut workbook.styles);

    let mut shared = HashMap::new();
    let mut storage = Vec::with_capacity(tabs.len());
    let mut calculation_mode = None;
    for (tab_index, tab) in tabs.iter().enumerate() {
        let mut runs = SheetStorage::default();
        let mut sheet = Sheet::new(tab.name());
        sheet.visibility = match tab.visibility() {
            litchi_xls::SheetVisibility::Visible => Visibility::Visible,
            litchi_xls::SheetVisibility::Hidden => Visibility::Hidden,
            litchi_xls::SheetVisibility::VeryHidden => Visibility::VeryHidden,
        };
        sheet.kind = match tab.kind() {
            litchi_xls::SheetKind::WorksheetOrDialog => SheetKind::Worksheet,
            litchi_xls::SheetKind::MacroSheet => SheetKind::Macro,
            litchi_xls::SheetKind::ChartSheet => SheetKind::Chart,
            litchi_xls::SheetKind::VbaModule => SheetKind::Macro,
        };
        let worksheet = tab
            .parsed_worksheet_index()
            .and_then(|index| reader.xls_worksheet(index).ok());
        if sheet_kind_finding(sheet.kind, target, worksheet.is_some())
            && !(target == FileFormat::Xlsx && sheet.kind == SheetKind::Chart)
        {
            recorder.dropped(
                Category::SheetKinds,
                Location::Sheet { sheet: tab_index },
                Reason::NotYetSupported,
            )?;
        }
        if let Some(worksheet) = worksheet {
            // BIFF stores the setting once per worksheet. The package
            // formats have a single workbook setting.
            use litchi_xlsx::calculation_properties::Mode;
            let mode = match worksheet.calculation().mode() {
                litchi_xls::CalculationMode::Manual => Mode::Manual,
                litchi_xls::CalculationMode::Automatic => Mode::Automatic,
                litchi_xls::CalculationMode::AutomaticExceptTables => Mode::AutomaticExceptTables,
            };
            if mode != *calculation_mode.get_or_insert(mode) {
                recorder.degraded(
                    Category::Calculation,
                    Location::Sheet { sheet: tab_index },
                    Reason::NotRepresentable,
                )?;
            }
            read_sheet(
                target,
                reader,
                worksheet,
                &context,
                &xf_map,
                tab_index,
                &mut sheet,
                &mut workbook.strings,
                &mut shared,
                &mut runs,
                &mut parts,
                recorder,
            )?;
        }
        if target == FileFormat::Xlsx && !runs.blanks.is_empty() {
            parts.set_blank_runs(tab_index, std::mem::take(&mut runs.blanks));
        }
        storage.push(runs);
        workbook.sheets.push(sheet);
    }
    if workbook.active_sheet >= workbook.sheets.len() {
        workbook.active_sheet = 0;
    }
    use litchi_xls::sheet_features::FeatureSet as F;
    let features_reader = tabs
        .iter()
        .any(|t| t.parsed_worksheet_index().is_some())
        .then(|| package.sheet_feature_reader().ok())
        .flatten();
    let sheet_spelling = std::cell::OnceCell::new();
    let mut omitted_ods_charts = false;
    let mut images = super::drawings::Images::default();
    let digit = super::drawings::digit_width(&workbook.styles);
    for (index, tab) in tabs.iter().enumerate() {
        let sheet = &mut workbook.sheets[index];
        let chart_sheet = sheet.kind == SheetKind::Chart;
        let mut has_chart = chart_sheet;
        let mut anchors = Vec::new();
        let mut objects = Vec::new();
        let worksheet = tab
            .parsed_worksheet_index()
            .and_then(|i| reader.xls_worksheet(i).ok());
        let mut formats = worksheet
            .filter(|_| matches!(target, FileFormat::Xlsx | FileFormat::Xlsb))
            .map(|ws| ws.visual_rules_with_context(reader, &context))
            .unwrap_or_default();
        let mut features = litchi_xls::sheet_features::Features::default();
        if let Some(reader_view) = &features_reader
            && worksheet.is_some()
            && let Ok(records) = reader_view.worksheet(index)
        {
            has_chart |= records.has_chart();
            let selection = if target == FileFormat::Xlsb && !binary_drawings {
                F::NOTES | F::HYPERLINKS | F::AUTO_FILTER | F::PAGE_BREAKS | F::DRAWINGS
            } else if target == FileFormat::Xlsx || binary_drawings {
                F::NOTES | F::HYPERLINKS | F::AUTO_FILTER | F::PAGE_BREAKS
            } else {
                F::ALL
            };
            features = records.features(selection).unwrap_or_default();
            if target == FileFormat::Xlsx || binary_drawings {
                let mut drawing = records.drawing_content();
                if binary_drawings {
                    for item in &drawing.drawings {
                        let category = if item.drawing.kind
                            == litchi_xls::sheet_features::DrawingKind::Picture
                        {
                            Category::Images
                        } else {
                            Category::Shapes
                        };
                        // The XLSB grid can use different widths and font
                        // metrics. The drawing retains converted EMU offsets.
                        recorder.degraded(
                            category,
                            Location::SheetObject {
                                sheet: index,
                                index: item.order,
                            },
                            Reason::Approximated,
                        )?;
                    }
                }
                anchors = std::mem::take(&mut drawing.chart_anchors);
                objects = super::drawings::add(
                    reader_view,
                    sheet,
                    &mut drawing,
                    &mut images,
                    index,
                    digit,
                    recorder,
                )?;
            } else {
                if !features.drawings.is_empty() {
                    recorder.dropped(
                        Category::Shapes,
                        Location::Sheet { sheet: index },
                        Reason::NotYetSupported,
                    )?;
                }
                if target != FileFormat::Xlsb {
                    formats = std::mem::take(&mut features.formats)
                        .into_iter()
                        .map(|f| (f, Default::default()))
                        .collect();
                }
            }
        }
        for link in features.hyperlinks.drain(..) {
            // A BIFF document link exposes its location through address()
            // too. A resolved local cell needs only the location field in
            // SpreadsheetML and BrtHLink, with no external relationship.
            let internal = matches!(target, FileFormat::Xlsx | FileFormat::Xlsb)
                && link.moniker().is_none()
                && link.location().is_some_and(|location| {
                    let names = sheet_spelling
                        .get_or_init(|| sheet_names.iter().map(String::as_str).collect());
                    local_destination(location, names)
                });
            let range = link.range();
            sheet.hyperlinks.push(crate::sheet::model::Hyperlink {
                range: Range::new(
                    u32::from(range.first_row()),
                    u32::from(range.first_column()),
                    u32::from(range.last_row()),
                    u32::from(range.last_column()),
                ),
                target: link
                    .address()
                    .filter(|address| !internal && !address.is_empty())
                    .map(str::to_owned),
                location: link.location().map(str::to_owned),
                display: link.display_name().map(str::to_owned),
                tooltip: link.tooltip().map(str::to_owned),
            });
        }
        read_features(
            features,
            formats,
            target,
            index,
            (sheet, &mut storage[index]),
            &mut parts,
            recorder,
        )?;
        if has_chart {
            if target == FileFormat::Xlsx || binary_drawings {
                let chart_names = OperandContext {
                    book: &context,
                    surface: litchi_sheet::names::NameUse::Chart,
                    dependencies: None,
                };
                let charts = super::charts::read(
                    package,
                    index,
                    &workbook,
                    &anchors,
                    binary_drawings,
                    &chart_names,
                    recorder,
                )?;
                if chart_sheet && charts.is_empty() {
                    recorder.dropped(
                        Category::SheetKinds,
                        Location::Sheet { sheet: index },
                        Reason::UnreadableSource,
                    )?;
                }
                objects.extend(charts);
            } else if target == FileFormat::Ods {
                omitted_ods_charts = true;
            } else {
                let count = package
                    .sheet_charts_with_details(index)
                    .map_or(1, |v| v.len().max(1));
                for ordinal in 0..count {
                    recorder.dropped(
                        Category::Charts,
                        Location::SheetObject {
                            sheet: index,
                            index: ordinal,
                        },
                        Reason::NotYetSupported,
                    )?;
                }
            }
        }
        objects.sort_by_key(|(order, _)| *order);
        if binary_drawings && !objects.is_empty() {
            drawing_hosts.push(workbook.sheets[index].name.clone());
            let host = drawing_hosts.len() - 1;
            for (_, drawing) in objects {
                drawing_parts.add_drawing(host, drawing);
            }
        } else {
            for (_, drawing) in objects {
                parts.add_drawing(index, drawing);
            }
        }
    }
    if omitted_ods_charts {
        recorder.dropped(
            Category::Charts,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    if target == FileFormat::Xlsx && recorder.options().xlsm {
        match package.vba_project_bin() {
            Ok(Some(project)) => {
                parts.set_vba_project(project);
                if let Some(name) = reader.vba_metadata().workbook_code_name() {
                    parts.set_workbook_code_name(name);
                }
                for (sheet, tab) in tabs.iter().enumerate() {
                    if let Some(name) = tab
                        .parsed_worksheet_index()
                        .and_then(|i| reader.xls_worksheet(i).ok())
                        .and_then(|ws| ws.vba_code_name())
                    {
                        parts.set_sheet_code_name(sheet, name);
                    }
                }
                recorder.converted(Category::Macros, 1);
            },
            Ok(None) => {},
            Err(error) => unreadable_vba(error, recorder)?,
        }
    } else {
        match package.has_vba_project() {
            Ok(true) => recorder.dropped(
                Category::Macros,
                Location::Document,
                if target == FileFormat::Xlsx {
                    Reason::RequiresXlsm { extension: ".xlsm" }
                } else {
                    Reason::NotYetSupported
                },
            )?,
            Ok(false) => {},
            Err(error) => unreadable_vba(error, recorder)?,
        }
    }
    for ordinal in context.filter_uses.into_inner() {
        if let Some(alias) = context
            .names
            .declaration(ordinal)
            .and_then(|p| p.filter_alias())
            && let Some(filter) = context
                .filter_definitions
                .get(&ordinal)
                .and_then(|&i| workbook.names.get(i))
        {
            workbook
                .names
                .push(super::super::names::filter_alias(alias, filter));
            recorder.published_name(ordinal, workbook.names.len());
        }
    }
    workbook.external_books = context.books.clone();
    parts.set_calculation_mode(calculation_mode.unwrap_or_default());
    Ok(ReadWorkbook {
        workbook,
        storage,
        objects: parts,
        drawing_hosts,
        drawing_objects: drawing_parts,
        indexed_operands,
    })
}

fn unreadable_vba(error: litchi_xls::package::Error, recorder: &mut Recorder<'_>) -> Result<()> {
    use litchi_cfb::OleError;
    use litchi_xls::package::Error as Source;
    match error {
        Source::InvalidData(_)
        | Source::Cfb(
            OleError::InvalidFormat(_)
            | OleError::InvalidData(_)
            | OleError::CorruptedFile(_)
            | OleError::StreamNotFound
            | OleError::NotOleFile
            | OleError::Io(_),
        ) => recorder.dropped(
            Category::Macros,
            Location::Document,
            Reason::UnreadableSource,
        ),
        // Allocation limits and source-version failures still apply to the whole conversion.
        other => Err(Error::read(FileFormat::Xls, other)),
    }
}

/// A supporting workbook formulas refer through.
#[derive(Debug, Clone, PartialEq, Eq)]
enum SupBook {
    Internal,
    AddIn,
    /// Another workbook, by its encoded path, with its sheet names.
    External {
        path: String,
        sheets: Vec<String>,
    },
    /// A DDE or OLE link, or a book formulas cannot refer to.
    Other,
}

/// One EXTERNSHEET entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Xti {
    sup_book: u16,
    first: i16,
    last: i16,
}

/// Resolves sheet, name and external references of the source workbook.
struct Context {
    sheet_names: Vec<String>,
    sup_books: Vec<SupBook>,
    xti: Vec<Xti>,
    /// Defined names by one-based NAME index.
    names: litchi_sheet::names::NameProjection,

    filter_definitions: HashMap<usize, usize>,
    filter_uses: std::cell::RefCell<std::collections::BTreeSet<usize>>,
    qualify_names: bool,
    extern_names: Vec<litchi_sheet::names::NameTable>,
    /// The model external book (one-based) of each external SUPBOOK.
    book_of: Vec<Option<u32>>,
    books: Vec<ExternalBook>,
}

impl Context {
    fn new(reader: &Reader, sheet_names: &[String], target: FileFormat) -> Self {
        let mut context = Self {
            sheet_names: sheet_names.to_vec(),
            sup_books: Vec::new(),
            xti: Vec::new(),
            names: indexed_names(reader, sheet_names, target),

            filter_uses: Default::default(),
            filter_definitions: HashMap::new(),
            // Only native BIFF can keep an ordinal without spelling out
            // the target sheet. Textual consumers need the selected scope.
            qualify_names: target != FileFormat::Xls,
            extern_names: Vec::new(),
            book_of: Vec::new(),
            books: Vec::new(),
        };
        let links = reader.external_links();
        context.sup_books = links
            .supporting_books()
            .iter()
            .map(|book| match book {
                SupportingBook::SelfReference => SupBook::Internal,
                SupportingBook::AddIn => SupBook::AddIn,
                SupportingBook::ExternalWorkbook(book) => SupBook::External {
                    path: book.encoded_virtual_path().to_owned(),
                    sheets: book
                        .sheets()
                        .iter()
                        .map(|sheet| sheet.name().to_owned())
                        .collect(),
                },
                _ => SupBook::Other,
            })
            .collect();
        context.xti = links
            .sheet_references()
            .iter()
            .map(|reference| Xti {
                sup_book: reference.supporting_book_index(),
                first: reference.first_sheet_index(),
                last: reference.last_sheet_index(),
            })
            .collect();
        context.extern_names =
            vec![litchi_sheet::names::NameTable::default(); context.sup_books.len()];
        for name in links.external_names() {
            let text = match name.body() {
                NameBody::ExternalDefinedName { name, .. }
                | NameBody::AddInFunction { name, .. }
                | NameBody::DdeOrOle { name, .. }
                | NameBody::DdeStandardDocumentName { name } => name.clone(),
            };
            if let Some(names) = context
                .extern_names
                .get_mut(usize::from(name.supporting_book_index()))
            {
                let local = match name.body() {
                    NameBody::ExternalDefinedName { sheet_index, .. } => {
                        sheet_index.map(usize::from)
                    },
                    _ => None,
                };
                names.push(NameScope::from_sheet(local), None, text);
            }
        }
        for (index, sup_book) in context.sup_books.iter().enumerate() {
            if let SupBook::External { path, sheets } = sup_book {
                context.books.push(ExternalBook {
                    target: decode_virtual_path(path),
                    sheets: sheets.clone(),
                    names: context.extern_names[index]
                        .entries()
                        .iter()
                        .map(|b| b.spelling.clone())
                        .collect(),
                });
                context
                    .book_of
                    .push(u32::try_from(context.books.len()).ok());
            } else {
                context.book_of.push(None);
            }
        }
        context
    }

    fn indexed_name(
        &self,
        index: u16,
        qualify: bool,
        surface: litchi_sheet::names::NameUse,
    ) -> Option<NameTarget> {
        let ordinal = usize::from(index).checked_sub(1)?;
        let name = self.names.reference(ordinal, surface, qualify)?;
        if self.names.declaration(ordinal)?.filter_alias().is_some() {
            self.filter_uses.borrow_mut().insert(ordinal);
        }
        Some(name_target(&name.name, name.scope))
    }

    fn sheet_name(&self, index: i16) -> Option<String> {
        usize::try_from(index)
            .ok()
            .and_then(|index| self.sheet_names.get(index))
            .cloned()
    }
}

fn indexed_names(
    reader: &Reader,
    sheets: &[String],
    target: FileFormat,
) -> litchi_sheet::names::NameProjection {
    use litchi_sheet::names::{BuiltinName, NameTable};

    // Excel resolves the bare and _xlnm. spellings of a built-in to the
    // same name. Route a conflicting user name through the projection's
    // reserved-name escaping so every indexed operand gets its new spelling.
    let mut reserved = NameTable::default();
    if matches!(target, FileFormat::Xlsx | FileFormat::Xlsb) {
        for name in reader.defined_name_records() {
            if matches!(name.kind, litchi_xls::DefinedNameKind::BuiltIn(_)) {
                reserved.push_binding(name.binding(0));
            }
        }
    }
    let mut table = NameTable::default();
    for (i, name) in reader.defined_name_records().iter().enumerate() {
        let mut binding = name.binding(i);
        if binding.builtin.is_none()
            && !reserved.entries().is_empty()
            && !binding.spelling.contains('.')
            && let Some(builtin) = BuiltinName::from_name(&binding.spelling)
            && reserved.builtin(builtin, binding.scope).is_some()
        {
            binding.spelling.insert_str(0, "_xlnm.");
        }
        table.push_binding(binding);
    }
    let grids: Vec<_> = reader
        .sheets()
        .iter()
        .enumerate()
        .filter_map(|(i, s)| s.parsed_worksheet_index().map(|_| i))
        .collect();
    litchi_sheet::names::NameProjection::new(
        table,
        sheets.to_vec(),
        &grids,
        match target {
            FileFormat::Xlsb => litchi_sheet::names::NameOutput::Xlsb,
            FileFormat::Xls => litchi_sheet::names::NameOutput::Native,
            _ => litchi_sheet::names::NameOutput::SpreadsheetMl,
        },
    )
}

/// Decodes an encoded BIFF8 virtual path ([MS-XLS] 2.5.277) into a file
/// path or URL.
pub(crate) fn decode_virtual_path(path: &str) -> String {
    let mut chars = path.chars().peekable();
    let mut out = String::new();
    match chars.peek() {
        Some('\u{1}') => {
            chars.next();
        },
        Some('\u{2}') => {
            chars.next();
            return chars.collect();
        },
        _ => return path.to_owned(),
    }
    while let Some(c) = chars.next() {
        match c {
            '\u{1}' => {
                if let Some(drive) = chars.next() {
                    if drive == '@' {
                        out.push_str("\\\\");
                    } else {
                        out.push(drive);
                        out.push_str(":\\");
                    }
                }
            },
            '\u{2}' | '\u{3}' => out.push('\\'),
            '\u{4}' => out.push_str("..\\"),
            '\u{5}' => {
                // A URL: a length byte, then the URL.
                chars.next();
            },
            '\u{6}' | '\u{7}' | '\u{8}' => {},
            other => out.push(other),
        }
    }
    out
}

impl DecodeContext for Context {
    fn scope(&self, ixti: u16) -> Option<SheetScope> {
        let xti = self.xti.get(usize::from(ixti))?;
        let sup_book = self.sup_books.get(usize::from(xti.sup_book))?;
        // Either endpoint of an internal or external sheet span can be deleted.
        if xti.first == -1 || xti.last == -1 {
            return Some(SheetScope::Deleted);
        }
        match sup_book {
            SupBook::Internal => {
                if xti.first < 0 {
                    return Some(SheetScope::Deleted);
                }
                let first = self.sheet_name(xti.first)?;
                let last = self.sheet_name(xti.last)?;
                Some(if first == last {
                    SheetScope::Sheet(first)
                } else {
                    SheetScope::Span(first, last)
                })
            },
            SupBook::External { sheets, .. } => {
                let book = (*self.book_of.get(usize::from(xti.sup_book))?)?;
                let name = |index: i16| {
                    usize::try_from(index)
                        .ok()
                        .and_then(|index| sheets.get(index))
                        .cloned()
                };
                let first = name(xti.first);
                let last = name(xti.last).filter(|last| Some(last) != first.as_ref());
                Some(SheetScope::External { book, first, last })
            },
            _ => None,
        }
    }

    fn name(&self, index: u16) -> Option<NameTarget> {
        self.indexed_name(
            index,
            self.qualify_names,
            litchi_sheet::names::NameUse::Formula,
        )
    }

    fn extern_name(&self, ixti: u16, index: u16) -> Option<NameTarget> {
        self.external_operand(ixti, index, litchi_sheet::names::NameUse::Formula)
    }
}

impl Context {
    fn external_operand(
        &self,
        ixti: u16,
        index: u16,
        surface: litchi_sheet::names::NameUse,
    ) -> Option<NameTarget> {
        let xti = self.xti.get(usize::from(ixti))?;
        let sup_book = usize::from(xti.sup_book);
        match self.sup_books.get(sup_book)? {
            SupBook::Internal => self.indexed_name(index, true, surface),
            SupBook::AddIn => {
                let name = self
                    .extern_names
                    .get(sup_book)?
                    .indexed(usize::from(index).checked_sub(1)?)?;
                Some(NameTarget::Function(function_name(&name.spelling)))
            },
            SupBook::External { sheets, .. } => {
                let name = self
                    .extern_names
                    .get(sup_book)?
                    .indexed(usize::from(index).checked_sub(1)?)?;
                if !self.extern_names[sup_book].unique(name.ordinal) {
                    return None;
                }
                let first = match name.scope {
                    NameScope::Sheet(tab) => Some(sheets.get(tab)?.clone()),
                    NameScope::Workbook => None,
                };
                let book = (*self.book_of.get(sup_book)?)?;
                Some(NameTarget::Defined(NameRef {
                    scope: SheetScope::External {
                        book,
                        first,
                        last: None,
                    },
                    name: name.spelling.clone(),
                }))
            },
            SupBook::Other => None,
        }
    }
}

/// A name operand: a function name when it carries the future-function
/// prefix, a defined name otherwise.
struct OperandContext<'a> {
    book: &'a Context,
    surface: litchi_sheet::names::NameUse,
    dependencies: Option<&'a std::cell::RefCell<Vec<usize>>>,
}
impl OperandContext<'_> {
    fn record(&self, index: u16) {
        if let (Some(deps), Some(i)) = (self.dependencies, index.checked_sub(1)) {
            deps.borrow_mut().push(usize::from(i));
        }
    }
}
impl DecodeContext for OperandContext<'_> {
    fn scope(&self, ixti: u16) -> Option<SheetScope> {
        self.book.scope(ixti)
    }
    fn name(&self, index: u16) -> Option<NameTarget> {
        self.record(index);
        self.book
            .indexed_name(index, self.book.qualify_names, self.surface)
    }
    fn extern_name(&self, ixti: u16, index: u16) -> Option<NameTarget> {
        if self
            .book
            .xti
            .get(usize::from(ixti))
            .and_then(|xti| self.book.sup_books.get(usize::from(xti.sup_book)))
            .is_some_and(|s| matches!(s, SupBook::Internal))
        {
            self.record(index);
        }
        self.book.external_operand(ixti, index, self.surface)
    }
}

fn name_target(name: &str, scope: SheetScope) -> NameTarget {
    if name.starts_with("_xlfn.") {
        NameTarget::Function(function_name(name))
    } else {
        NameTarget::Defined(NameRef {
            scope,
            name: name.to_owned(),
        })
    }
}

/// The SpreadsheetML spelling of a function BIFF8 calls through a name:
/// functions BIFF12 knows lose the `_xlfn.` prefix; others keep it.
pub(crate) fn function_name(name: &str) -> String {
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

fn color_of(index: u16) -> Color {
    match index {
        0x7FFF | 0x40 | 0x41 | 0x51 | 0x4D | 0x4E => Color::Auto,
        index => Color::Indexed(index),
    }
}

fn read_font(font: &litchi_xls::Font) -> Font {
    Font {
        name: font.name().to_owned(),
        height: font.height_twips(),
        bold: font.weight() >= 700,
        italic: font.is_italic(),
        strike: font.is_struck_out(),
        outline: font.is_outline(),
        shadow: font.has_shadow(),
        underline: match font.underline() {
            litchi_xls::FontUnderline::None => Underline::None,
            litchi_xls::FontUnderline::Single => Underline::Single,
            litchi_xls::FontUnderline::Double => Underline::Double,
            litchi_xls::FontUnderline::SingleAccounting => Underline::SingleAccounting,
            litchi_xls::FontUnderline::DoubleAccounting => Underline::DoubleAccounting,
        },
        script: match font.escapement() {
            litchi_xls::FontEscapement::Normal => Script::Baseline,
            litchi_xls::FontEscapement::Superscript => Script::Superscript,
            litchi_xls::FontEscapement::Subscript => Script::Subscript,
        },
        color: color_of(font.color_index()),
        family: match font.family() {
            litchi_xls::FontFamily::NotApplicable => 0,
            litchi_xls::FontFamily::Roman => 1,
            litchi_xls::FontFamily::Swiss => 2,
            litchi_xls::FontFamily::Modern => 3,
            litchi_xls::FontFamily::Script => 4,
            litchi_xls::FontFamily::Decorative => 5,
        },
        charset: charset_code(font.charset()),
    }
}

fn charset_code(charset: litchi_xls::FontCharset) -> u8 {
    use litchi_xls::FontCharset as C;
    match charset {
        C::Ansi => 0,
        C::Default => 1,
        C::Symbol => 2,
        C::Mac => 77,
        C::ShiftJis => 128,
        C::Korean => 129,
        C::Johab => 130,
        C::Gb2312 => 134,
        C::ChineseBig5 => 136,
        C::Greek => 161,
        C::Turkish => 162,
        C::Vietnamese => 163,
        C::Hebrew => 177,
        C::Arabic => 178,
        C::Baltic => 186,
        C::Russian => 204,
        C::Thai => 222,
        C::EastEurope => 238,
        C::Oem => 255,
    }
}

fn line(side: &litchi_xls::BorderSide) -> Line {
    use litchi_xls::BorderStyle as B;
    let style = match side.style() {
        B::None => LineStyle::None,
        B::Thin => LineStyle::Thin,
        B::Medium => LineStyle::Medium,
        B::Dashed => LineStyle::Dashed,
        B::Dotted => LineStyle::Dotted,
        B::Thick => LineStyle::Thick,
        B::Double => LineStyle::Double,
        B::Hair => LineStyle::Hair,
        B::MediumDashed => LineStyle::MediumDashed,
        B::DashDot => LineStyle::DashDot,
        B::MediumDashDot => LineStyle::MediumDashDot,
        B::DashDotDot => LineStyle::DashDotDot,
        B::MediumDashDotDot => LineStyle::MediumDashDotDot,
        B::SlantedDashDot => LineStyle::SlantDashDot,
        _ => LineStyle::Thin,
    };
    Line {
        style,
        color: if style == LineStyle::None {
            Color::Auto
        } else {
            color_of(side.color_index())
        },
    }
}

fn fill(fill: &litchi_xls::CellFill) -> Fill {
    use litchi_xls::FillPattern as P;
    let pattern = match fill.pattern() {
        P::None => Pattern::None,
        P::Solid => Pattern::Solid,
        P::MediumGray => Pattern::MediumGray,
        P::DarkGray => Pattern::DarkGray,
        P::LightGray => Pattern::LightGray,
        P::DarkHorizontal => Pattern::DarkHorizontal,
        P::DarkVertical => Pattern::DarkVertical,
        P::DarkDown => Pattern::DarkDown,
        P::DarkUp => Pattern::DarkUp,
        P::DarkGrid => Pattern::DarkGrid,
        P::DarkTrellis => Pattern::DarkTrellis,
        P::LightHorizontal => Pattern::LightHorizontal,
        P::LightVertical => Pattern::LightVertical,
        P::LightDown => Pattern::LightDown,
        P::LightUp => Pattern::LightUp,
        P::LightGrid => Pattern::LightGrid,
        P::LightTrellis => Pattern::LightTrellis,
        P::Gray0625 => Pattern::Gray0625,
        _ => Pattern::Gray125,
    };
    if pattern == Pattern::None {
        return Fill::default();
    }
    Fill {
        pattern,
        foreground: color_of(fill.foreground_color_index()),
        background: color_of(fill.background_color_index()),
        gradient: false,
    }
}

fn alignment(alignment: &litchi_xls::CellAlignment) -> Alignment {
    use litchi_xls::{
        HorizontalAlignment as H, ReadingOrder as R, TextRotation as T, VerticalAlignment as V,
    };
    Alignment {
        horizontal: match alignment.horizontal() {
            H::General => HAlign::General,
            H::Left => HAlign::Left,
            H::Center => HAlign::Center,
            H::Right => HAlign::Right,
            H::Fill => HAlign::Fill,
            H::Justify => HAlign::Justify,
            H::CenterAcrossSelection => HAlign::CenterContinuous,
            H::Distributed => HAlign::Distributed,
        },
        vertical: match alignment.vertical() {
            V::Top => VAlign::Top,
            V::Center => VAlign::Center,
            V::Bottom => VAlign::Bottom,
            V::Justify => VAlign::Justify,
            V::Distributed => VAlign::Distributed,
        },
        wrap: alignment.wraps_text(),
        shrink: alignment.shrinks_to_fit(),
        rotation: match alignment.rotation() {
            T::None => 0,
            T::CounterClockwise(degrees) => degrees.min(90),
            T::Clockwise(degrees) => 90 + degrees.min(90),
            T::Vertical => 255,
        },
        indent: alignment.indent(),
        reading_order: match alignment.reading_order() {
            R::Context => 0,
            R::LeftToRight => 1,
            R::RightToLeft => 2,
        },
    }
}

fn intern<T: PartialEq>(table: &mut Vec<T>, value: T) -> u32 {
    let index = table
        .iter()
        .position(|held| *held == value)
        .unwrap_or_else(|| {
            table.push(value);
            table.len() - 1
        });
    u32::try_from(index).unwrap_or(0)
}

/// Where each BIFF8 XF index lands in the model: a cell XF index.
struct XfMap {
    cell: HashMap<u16, u32>,
    font: HashMap<u16, u32>,
}

impl XfMap {
    fn cell(&self, index: u16) -> u32 {
        self.cell.get(&index).copied().unwrap_or(0)
    }

    fn font(&self, index: u16) -> u32 {
        self.font.get(&index).copied().unwrap_or(0)
    }
}

fn read_styles(reader: &Reader, styles: &mut Styles) -> XfMap {
    // Fonts by logical index (index 4 does not exist in BIFF8).
    styles.fonts.clear();
    let mut font_index: HashMap<u16, u32> = HashMap::new();
    for font in reader.fonts() {
        let index = intern(&mut styles.fonts, read_font(font));
        font_index.insert(font.index(), index);
    }
    if styles.fonts.is_empty() {
        styles.fonts.push(Font::default());
    }
    styles.number_formats = reader
        .number_formats()
        .iter()
        .filter(|format| {
            !crate::sheet::numfmt::is_builtin_id(format.id()) || format.is_builtin_override()
        })
        .map(|format| (format.id(), format.code().to_owned()))
        .collect();
    styles.style_xfs.clear();
    styles.cell_xfs.clear();
    let mut style_index: HashMap<u16, u32> = HashMap::new();
    let mut cell = HashMap::new();
    let convert = |xf: &litchi_xls::ExtendedFormat, styles: &mut Styles| Xf {
        font: font_index.get(&xf.font_index()).copied().unwrap_or(0),
        number_format: xf.number_format_id(),
        fill: intern(&mut styles.fills, fill(xf.fill())),
        border: {
            let borders = xf.borders();
            intern(
                &mut styles.borders,
                Border {
                    left: line(borders.left()),
                    right: line(borders.right()),
                    top: line(borders.top()),
                    bottom: line(borders.bottom()),
                    diagonal: line(borders.diagonal()),
                    diagonal_up: borders.diagonal_up(),
                    diagonal_down: borders.diagonal_down(),
                },
            )
        },
        alignment: alignment(xf.alignment()),
        locked: xf.locked(),
        hidden: xf.hidden(),
        quote_prefix: xf.quote_prefix(),
        parent: None,
    };
    for xf in reader.extended_formats() {
        if !xf.is_cell_format() {
            let model = convert(xf, styles);
            let index = u32::try_from(styles.style_xfs.len()).unwrap_or(0);
            styles.style_xfs.push(model);
            style_index.insert(xf.index(), index);
        }
    }
    for xf in reader.extended_formats() {
        if xf.is_cell_format() {
            let mut model = convert(xf, styles);
            model.parent = Some(
                xf.parent_style_xf_index()
                    .and_then(|parent| style_index.get(&parent).copied())
                    .unwrap_or(0),
            );
            let index = u32::try_from(styles.cell_xfs.len()).unwrap_or(0);
            styles.cell_xfs.push(model);
            cell.insert(xf.index(), index);
        }
    }
    if styles.style_xfs.is_empty() {
        styles.style_xfs.push(Xf {
            parent: None,
            ..Xf::default()
        });
    }
    if styles.cell_xfs.is_empty() {
        styles.cell_xfs.push(Xf::default());
    }
    styles.cell_styles.clear();
    for style in reader.cell_styles() {
        let Some(&xf) = style_index.get(&style.xf()) else {
            continue;
        };
        let (name, builtin) = match style.kind() {
            CellStyleKind::User(name) => (name.clone(), None),
            CellStyleKind::BuiltIn { id, outline_level } => (
                builtin_style_name(*id, *outline_level),
                Some((*id, *outline_level)),
            ),
        };
        styles.cell_styles.push(CellStyle {
            name,
            xf,
            builtin,
            hidden: false,
        });
    }
    if !styles
        .cell_styles
        .iter()
        .any(|style| style.builtin == Some((0, 0)))
    {
        styles.cell_styles.insert(
            0,
            CellStyle {
                name: "Normal".to_owned(),
                xf: 0,
                builtin: Some((0, 0)),
                hidden: false,
            },
        );
    }
    XfMap {
        cell,
        font: font_index,
    }
}

/// The English name of a built-in cell style.
pub(crate) fn builtin_style_name(id: u8, level: u8) -> String {
    match id {
        0 => "Normal".to_owned(),
        1 => format!("RowLevel_{}", level + 1),
        2 => format!("ColLevel_{}", level + 1),
        3 => "Comma".to_owned(),
        4 => "Currency".to_owned(),
        5 => "Percent".to_owned(),
        6 => "Comma [0]".to_owned(),
        7 => "Currency [0]".to_owned(),
        8 => "Hyperlink".to_owned(),
        9 => "Followed Hyperlink".to_owned(),
        other => format!("Style {other}"),
    }
}

#[allow(
    clippy::too_many_arguments,
    reason = "the sheet reader threads the workbook-wide tables it fills"
)]
fn read_sheet(
    target: FileFormat,
    reader: &Reader,
    worksheet: &litchi_xls::Worksheet,
    context: &Context,
    xf_map: &XfMap,
    sheet_index: usize,
    sheet: &mut Sheet,
    strings: &mut Vec<RichText>,
    shared: &mut HashMap<u32, u32>,
    runs: &mut SheetStorage,
    parts: &mut litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    if matches!(target, FileFormat::Xlsx | FileFormat::Xlsb) {
        read_validations(worksheet, context, sheet_index, sheet, target, recorder)?;
    }
    worksheet.visit_stored_cells(|view| -> Result<()> {
        let cell = match view {
            litchi_xls::worksheet::StoredCellView::Cell(cell) => cell,
            litchi_xls::worksheet::StoredCellView::Blank { row, column, xf_index } => {
                let xf = xf_map.cell(xf_index);
                if matches!(target, FileFormat::Xlsb | FileFormat::Xlsx | FileFormat::Ods) {
                    runs.push(&mut sheet.cells, row.into(), column.into(), xf);
                } else {
                    sheet.cells.push(Cell {
                        row: row.into(),
                        column: column.into(),
                        xf,
                        value: Value::Blank,
                        formula: None,
                    });
                }
                return Ok(());
            },
        };
        let (row, column) = (cell.row(), cell.column());
        let mut value = match cell.value() {
            CellValue::Empty => Value::Blank,
            CellValue::Bool(flag) => Value::Bool(*flag),
            CellValue::Int(number) => Value::Number(*number as f64),
            CellValue::Float(number) | CellValue::DateTime(number) => Value::Number(*number),
            CellValue::String(text) => {
                // A shared BIFF string owns its rich runs as well as its text.
                let key = cell.shared_string_index();
                if let Some(index) = key.and_then(|key| shared.get(&key)) {
                    Value::Text(*index)
                } else {
                    let mut rich = RichText::plain(text.clone());
                    if let Some(properties) = reader.shared_string_properties_for_cell(cell) {
                        rich.runs = properties
                            .formatting_runs
                            .iter()
                            .map(|run| Run {
                                start: u32::from(run.character_index),
                                font: xf_map.font(run.font_index),
                            })
                            .collect();
                    }
                    strings.push(rich);
                    let index = u32::try_from(strings.len() - 1).unwrap_or(0);
                    if let Some(key) = key {
                        shared.insert(key, index);
                    }
                    Value::Text(index)
                }
            },
            CellValue::Error(text) => crate::sheet::formula::ErrorValue::from_text(text)
                .map_or(Value::Blank, Value::Error),
            CellValue::Formula { cached_value, .. } => match cached_value.as_deref() {
                Some(CellValue::Float(number)) => Value::Number(*number),
                _ => Value::Blank,
            },
        };
        let mut formula = None;
        if cell.formula_bytes().is_some() || cell.formula().is_some() {
            match read_formula(cell, worksheet, context) {
                FormulaRead::Formula(read) => formula = Some(Box::new(read)),
                FormulaRead::ArrayMember => {},
                FormulaRead::Unreadable => crate::sheet::names::lost_formula(
                    recorder,
                    Location::Cell {
                        sheet: sheet_index,
                        row,
                        column,
                    },
                    &value,
                )?,
            }
            if matches!(value, Value::Text(index) if strings.get(index as usize).is_some_and(|text| text.text.is_empty()))
                && formula.is_none()
            {
                value = Value::Blank;
            }
        }
        let xf = xf_map.cell(cell.xf_index());
        if matches!(target, FileFormat::Xlsb | FileFormat::Xlsx | FileFormat::Ods) && value == Value::Blank && formula.is_none() {
            runs.push(&mut sheet.cells, row, column, xf);
        } else {
            #[cfg(feature = "ods")]
            if target == FileFormat::Ods {
                crate::sheet::ods::prepare_formula(runs, row, column, &value, &mut formula);
            }
            // A blank cache must stay distinguishable from an ordinary
            // blank when the following stored position extends a run.
            if target == FileFormat::Xlsx && value != Value::Blank
                && let Some(tree) = formula.take()
            {
                parts.push_cell_formula(sheet_index, sheet.cells.len(), *tree);
            } else if target == FileFormat::Xlsb && value != Value::Blank
                && formula.as_ref().is_some_and(|f| matches!(f.kind, FormulaKind::Normal))
                && let Some(tree) = formula.take()
            {
                let text = crate::sheet::xlsb::write::xlsb_text(&tree.expr);
                runs.binary_formulas.push((sheet.cells.len(), text));
            }
            sheet.cells.push(Cell { row, column, xf, value, formula });
        }
        Ok(())
    })?;
    // The XLS visitor guarantees unique positions in row-major order.

    let merges = worksheet
        .merged_cells()
        .iter()
        .map(|merge| {
            Range::new(
                u32::from(merge.first_row),
                u32::from(merge.first_col),
                u32::from(merge.last_row),
                u32::from(merge.last_col),
            )
        })
        .collect();
    sheet.merges = resolve_overlapping_merges(merges, sheet_index, recorder)?;
    let layout = worksheet.layout();
    sheet.default_row_height = Some(layout.default_row_height_twips());
    sheet.default_column_width = Some(f64::from(layout.default_column_width_chars()));
    sheet.outline_below = layout.summary_rows_below();
    sheet.outline_right = layout.summary_columns_right();
    sheet.page_setup.fit_to_page = layout.fit_to_page();
    for row in worksheet.row_layouts() {
        let info = RowInfo {
            height: row.has_custom_height().then(|| row.height_twips()),
            hidden: row.is_hidden(),
            outline: row.outline_level(),
            collapsed: row.is_collapsed(),
            xf: row.format_index().map(|index| xf_map.cell(index)),
        };
        if info != RowInfo::default() {
            sheet.rows.insert(u32::from(row.row()), info);
        }
    }
    for column in worksheet.column_layouts() {
        sheet.columns.push(ColumnInfo {
            first: u32::from(column.first_column()),
            last: u32::from(column.last_column()).min(255),
            width: Some(f64::from(column.width_256ths()) / 256.0),
            hidden: column.is_hidden(),
            outline: column.outline_level(),
            collapsed: column.is_collapsed(),
            xf: (column.format_index() != 15).then(|| xf_map.cell(column.format_index())),
        });
    }
    if let Some(extension) = worksheet.sheet_ext()
        && let Some(index) = extension.tab_color()
    {
        sheet.tab_color = Some(Color::Indexed(u16::from(index)));
    }
    if let Some(view) = worksheet.worksheet_view() {
        sheet.view = read_view(view);
    }
    let location = Location::Sheet { sheet: sheet_index };
    if worksheet
        .scenario_manager()
        .is_some_and(|manager| !manager.scenarios().is_empty())
    {
        recorder.dropped(Category::Scenarios, location, Reason::NotYetSupported)?;
    }
    if target == FileFormat::Xlsb {
        super::pivots::binary_losses(worksheet, sheet_index, recorder)?;
    }
    if !worksheet.list_objects().is_empty() {
        recorder.dropped(Category::WorksheetTables, location, Reason::NotYetSupported)?;
    }
    if let Some(setup) = worksheet.page_setup() {
        let model = &mut sheet.page_setup;
        let print = setup.print_setup();
        crate::sheet::model::project_first_page(
            parts,
            sheet_index,
            print.starting_page_number().map(i32::from),
            recorder,
        )?;
        model.paper_size = print.paper_size();
        model.scale = print.scale_percent();
        if model.fit_to_page {
            model.fit_width = Some(print.fit_width_pages());
            model.fit_height = Some(print.fit_height_pages());
        }
        model.landscape = print
            .orientation()
            .map(|orientation| matches!(orientation, litchi_xls::PrintOrientation::Landscape));
        model.margins = Some([
            setup.left_margin_inches().unwrap_or(0.75),
            setup.right_margin_inches().unwrap_or(0.75),
            setup.top_margin_inches().unwrap_or(1.0),
            setup.bottom_margin_inches().unwrap_or(1.0),
            print.header_margin_inches(),
            print.footer_margin_inches(),
        ]);
        model.center_horizontally = setup.is_horizontally_centered();
        model.center_vertically = setup.is_vertically_centered();
        model.print_gridlines = setup.print_gridlines();
        model.print_headings = setup.print_headers();
        (model.header, model.footer) = crate::sheet::model::repeating_sections(
            Some(setup.header()),
            Some(setup.footer()),
            target == FileFormat::Xlsb,
            location,
            recorder,
        )?;
        if let Some(extra) = setup.header_footer() {
            // An enabled alternate with empty text suppresses the ordinary
            // header and footer. Dropping the switch restores both.
            // The two layout switches default to true in SpreadsheetML.
            for (omitted, field) in [
                (extra.diff_first(), "HeaderFooter.differentFirst"),
                (extra.diff_odd_even(), "HeaderFooter.differentOddEven"),
                (!extra.scale_with_doc(), "HeaderFooter.scaleWithDoc"),
                (!extra.align_margins(), "HeaderFooter.alignWithMargins"),
            ] {
                if omitted {
                    recorder.unmapped(Category::HeadersFooters, location, field)?;
                }
            }
            for (text, field) in [
                (extra.even_header(), "HeaderFooter.evenHeader"),
                (extra.even_footer(), "HeaderFooter.evenFooter"),
                (extra.first_header(), "HeaderFooter.firstHeader"),
                (extra.first_footer(), "HeaderFooter.firstFooter"),
            ] {
                if !text.is_empty() {
                    recorder.unmapped(Category::HeadersFooters, location, field)?;
                }
            }
        }
        for (present, field) in [
            (
                print.print_order() == litchi_xls::PrintOrder::OverThenDown,
                "Setup.pageOrder",
            ),
            (print.is_black_and_white(), "Setup.blackAndWhite"),
            (print.is_draft_quality(), "Setup.draft"),
            (
                print.comments() != litchi_xls::PrintComments::None,
                "Setup.cellComments",
            ),
            (
                print.errors() != litchi_xls::PrintErrors::Displayed,
                "Setup.errors",
            ),
            (
                print.copies().is_some_and(|count| count > 1),
                "Setup.copies",
            ),
            (
                print.horizontal_resolution_dpi().is_some_and(|dpi| dpi > 0),
                "Setup.horizontalDpi",
            ),
            (
                print.vertical_resolution_dpi().is_some_and(|dpi| dpi > 0),
                "Setup.verticalDpi",
            ),
            (
                !setup.printer_driver_data().is_empty(),
                "PLS.printerDriverData",
            ),
        ] {
            if present {
                recorder.unmapped(Category::PrintSettings, location, field)?;
            }
        }
    }
    let protection = worksheet.protection();
    sheet.protection.protected = protection.is_protected();
    sheet.protection.objects = protection.objects_protected();
    sheet.protection.scenarios = protection.scenarios_protected();
    sheet.protection.password_hash = protection
        .password()
        .map(|password| password.raw())
        .filter(|raw| *raw != 0);
    Ok(())
}

fn read_view(view: &litchi_xls::view::View) -> SheetView {
    let mut model = SheetView {
        selected: view.is_selected(),
        gridlines: view.shows_gridlines(),
        headers: view.shows_row_column_headers(),
        zeros: view.shows_zero_values(),
        right_to_left: view.is_right_to_left(),
        formulas: view.shows_formulas(),
        page_layout_break: view.is_page_break_preview(),
        zoom: view.normal_zoom_percent(),
        top_row: u32::from(view.first_visible_row()),
        left_column: u32::from(view.first_visible_column()),
        pane: None,
        active_cell: None,
        selection: Vec::new(),
    };
    if let Some(pane) = view.pane() {
        model.pane = Some(if view.has_frozen_panes() {
            Pane::Frozen {
                rows: u32::from(pane.vertical_split()),
                columns: u32::from(pane.horizontal_split()),
                top_row: u32::from(pane.bottom_pane_top_row()),
                left_column: u32::from(pane.right_pane_left_column()),
            }
        } else {
            Pane::Split {
                x: f64::from(pane.horizontal_split()),
                y: f64::from(pane.vertical_split()),
                top_row: u32::from(pane.bottom_pane_top_row()),
                left_column: u32::from(pane.right_pane_left_column()),
            }
        });
    }
    if let Some(selection) = view.selections().last() {
        model.active_cell = Some((
            u32::from(selection.active_row()),
            u32::from(selection.active_column()),
        ));
        model.selection = selection
            .ranges()
            .iter()
            .map(|range| {
                Range::new(
                    u32::from(range.first_row()),
                    u32::from(range.first_column()),
                    u32::from(range.last_row()),
                    u32::from(range.last_column()),
                )
            })
            .collect();
    }
    model
}

enum FormulaRead {
    Formula(Formula),
    /// A non-anchor cell of an array formula: the anchor holds the formula.
    ArrayMember,
    Unreadable,
}

fn read_formula(
    cell: &litchi_xls::Cell,
    worksheet: &litchi_xls::Worksheet,
    context: &Context,
) -> FormulaRead {
    let row = cell.row();
    let column = cell.column();
    let origin = (row, column);
    if let Some(tokens) = cell.formula_bytes() {
        let extra = cell
            .formula_metadata()
            .and_then(litchi_xls::formula_metadata::Metadata::ancillary_bytes)
            .unwrap_or_default();
        match biff8::decode(tokens, extra, origin, context) {
            Ok(expr) => {
                return FormulaRead::Formula(Formula {
                    expr,
                    kind: FormulaKind::Normal,
                });
            },
            Err(DecodeError::Exp(anchor_row, anchor_column)) => {
                if let Some(array) = cell.array_formula() {
                    let range = array.range();
                    let range = Range::new(
                        u32::from(range.first().row()),
                        u32::from(range.first().col()),
                        u32::from(range.last().row()),
                        u32::from(range.last().col()),
                    );
                    if (range.first_row, range.first_column) != origin {
                        return FormulaRead::ArrayMember;
                    }
                    if let Ok(expr) = biff8::decode(array.tokens(), array.extra(), origin, context)
                    {
                        return FormulaRead::Formula(Formula {
                            expr,
                            kind: FormulaKind::Array(range),
                        });
                    }
                } else if let Some(shared) =
                    worksheet.shared_formula(row, column, (anchor_row, anchor_column))
                    && let Ok(expr) = biff8::decode(shared.tokens(), &[], origin, context)
                {
                    return FormulaRead::Formula(Formula {
                        expr,
                        kind: FormulaKind::Normal,
                    });
                }
            },
            Err(_) => {},
        }
    }
    // Fall back to the typed reader's rendered text.
    if let Some(array) = cell.array_formula() {
        let range = array.range();
        let range = Range::new(
            u32::from(range.first().row()),
            u32::from(range.first().col()),
            u32::from(range.last().row()),
            u32::from(range.last().col()),
        );
        if (range.first_row, range.first_column) != (row, column) {
            return FormulaRead::ArrayMember;
        }
        if let Some(expr) = cell.formula().and_then(unindexed_formula) {
            return FormulaRead::Formula(Formula {
                expr,
                kind: FormulaKind::Array(range),
            });
        }
        return FormulaRead::Unreadable;
    }
    match cell.formula().and_then(unindexed_formula) {
        Some(expr) => FormulaRead::Formula(Formula {
            expr: text::clean_rendered(expr),
            kind: FormulaKind::Normal,
        }),
        None => FormulaRead::Unreadable,
    }
}

/// Rendered fallback text has no BIFF name ordinals. If it mentions a name,
/// the caller must report the unreadable formula rather than guess its scope.
fn unindexed_formula(source: &str) -> Option<crate::sheet::formula::Expr> {
    use crate::sheet::formula::Expr;
    let expr = text::parse(source).ok()?;
    let mut has_name = false;
    expr.walk(&mut |n| has_name |= matches!(n, Expr::Name(_) | Expr::Call(Function::Custom(_), _)));
    (!has_name).then_some(expr)
}

fn read_names(
    reader: &Reader,
    context: &mut Context,
    workbook: &mut Workbook,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<(usize, String)>> {
    let mut indexed_operands = Vec::new();
    let names = reader.defined_name_records();
    let mut dependencies = vec![Vec::new(); names.len()];
    let mut definitions = Vec::new();
    let mut missing = Vec::new();
    for (index, name) in names.iter().enumerate() {
        let binding = context
            .names
            .table()
            .indexed(index)
            .expect("one binding per Lbl");
        let scope = binding.scope;
        let builtin = binding.builtin;
        let display = binding.spelling.clone();
        // A hidden procedure with a #NAME? body binds a formula token. A
        // workbook definition with the same prefix still belongs in the model.
        if name.hidden
            && name.procedure
            && !name.vba_procedure
            && scope == NameScope::Workbook
            && name.formula_tokens.as_slice()
                == [0x1c, litchi_sheet::formula::ErrorValue::Name.code()]
            && ((name.function && display.starts_with("_xlfn."))
                || (name.calculated_expression
                    && (display.starts_with("_xlpm.") || display.starts_with("_xlop."))))
        {
            continue;
        }
        let refs = std::cell::RefCell::new(Vec::new());
        let operands = OperandContext {
            book: context,
            surface: litchi_sheet::names::NameUse::Formula,
            dependencies: Some(&refs),
        };
        let formula = if name.formula_tokens.is_empty() {
            None
        } else {
            biff8::decode(&name.formula_tokens, &name.formula_extra, (0, 0), &operands)
                .ok()
                .or_else(|| {
                    name.formula
                        .as_deref()
                        .and_then(unindexed_formula)
                        .map(text::clean_rendered)
                })
        };
        dependencies[index] = refs.into_inner();
        if formula.is_none() || binding.kind.is_procedure() {
            missing.push(index);
        }
        let definition = DefinedName {
            name: display,
            builtin,
            scope,
            hidden: name.hidden,
            function: name.function,
            comment: name.comment.clone(),
            formula,
        };
        definitions.push((index, definition));
    }
    let unavailable = litchi_sheet::names::unavailable_names(&dependencies, missing);
    for index in &unavailable {
        context.names.omit(*index);
    }
    for (index, definition) in definitions {
        if unavailable.contains(&index) {
            recorder.dropped(
                Category::DefinedNames,
                Location::DefinedName { index },
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        }
        let projected = context
            .names
            .declaration(index)
            .expect("known name ordinal");
        if definition.scope != NameScope::Workbook && projected.filter_alias().is_some() {
            context
                .filter_definitions
                .insert(index, workbook.names.len());
        }
        if let Some(operand) = projected.indexed_operand() {
            indexed_operands.push((workbook.names.len(), operand.to_owned()));
        }
        super::super::names::publish(
            workbook,
            &context.names.table().entries()[index],
            projected,
            definition,
            recorder,
        )?;
    }
    Ok(indexed_operands)
}

fn area(area: &litchi_xls::sheet_features::Area) -> Range {
    Range::new(
        u32::from(area.first_row),
        u32::from(area.first_column),
        u32::from(area.last_row),
        u32::from(area.last_column),
    )
}

fn rendered(text: Option<&str>) -> Option<crate::sheet::formula::Expr> {
    text.and_then(|text| text::parse(text).ok())
        .map(text::clean_rendered)
}

/// Decode both DV operands at the first range's top-left cell. A missing
/// source operand and an operand the target cannot represent are distinct.
fn read_validations(
    worksheet: &litchi_xls::Worksheet,
    context: &Context,
    sheet_index: usize,
    sheet: &mut Sheet,
    destination: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    use crate::sheet::model::{CompareOp, DvKind, Validation};
    use litchi_xls::{
        DataValidationErrorStyle as S, DataValidationKind as K, DataValidationOperator as O,
    };
    for (ordinal, rule) in worksheet.data_validations().iter().enumerate() {
        let mut ranges: Vec<_> = rule
            .ranges()
            .iter()
            .map(|range| {
                Range::new(
                    range.first_row().into(),
                    range.first_column().into(),
                    range.last_row().into(),
                    range.last_column().into(),
                )
            })
            .collect();
        let origin = |ranges: &[Range]| {
            ranges
                .first()
                .map_or((0, 0), |range| (range.first_row, range.first_column))
        };
        let source = origin(&ranges);
        let split = ranges.len() > 1 && {
            let corners = ranges
                .iter()
                .flat_map(|r| [(r.first_row, r.first_column), (r.last_row, r.last_column)])
                .collect::<Vec<_>>();
            let operands = [rule.formula1(), rule.formula2()]
                .map(|f| f.map_or(&[][..], litchi_xls::DataValidationFormula::tokens));
            biff8::rule_needs_separate_origins(&operands, &corners, context)
        };
        ranges.sort_by_key(|r| (r.first_column, r.first_row, r.last_column, r.last_row));
        for ranges in ranges.chunks(if split { 1 } else { ranges.len().max(1) }) {
            let target = origin(ranges);
            let decode = |formula: &litchi_xls::DataValidationFormula| {
                if split {
                    biff8::decode_rule_area(formula.tokens(), source, target, context)
                } else {
                    biff8::decode_rebased_rule(formula.tokens(), source, target, context)
                }
            };
            let (Ok(mut formula1), Ok(formula2)) = (
                rule.formula1().map(decode).transpose(),
                rule.formula2().map(decode).transpose(),
            ) else {
                recorder.dropped(
                    Category::DataValidation,
                    Location::SheetObject {
                        sheet: sheet_index,
                        index: ordinal,
                    },
                    Reason::FormulaNotTranslatable,
                )?;
                continue;
            };
            if destination == FileFormat::Xlsx
                && formula1
                    .iter()
                    .chain(&formula2)
                    .any(|f| litchi_sheet::formula::rule::refusal(destination, f).is_some())
            {
                recorder.dropped(
                    Category::DataValidation,
                    Location::SheetObject {
                        sheet: sheet_index,
                        index: ordinal,
                    },
                    Reason::FormulaNotTranslatable,
                )?;
                continue;
            }
            if rule.explicit_list()
                && let Some(crate::sheet::formula::Expr::Text(list)) = &mut formula1
            {
                // BIFF separates items with NUL. SpreadsheetML uses comma with
                // no escape for a comma inside an item.
                if list.contains(',') {
                    recorder.dropped(
                        Category::DataValidation,
                        Location::SheetObject {
                            sheet: sheet_index,
                            index: ordinal,
                        },
                        Reason::NotRepresentable,
                    )?;
                    continue;
                }
                *list = list.replace('\0', ",");
            }
            let message = |value: Option<&str>| {
                value
                    .filter(|value| !value.is_empty() && *value != "\0")
                    .map(str::to_owned)
            };
            sheet.validations.push(Validation {
                ranges: ranges.to_vec(),
                kind: match rule.kind() {
                    K::Any => DvKind::Any,
                    K::Whole => DvKind::Whole,
                    K::Decimal => DvKind::Decimal,
                    K::List => DvKind::List,
                    K::Date => DvKind::Date,
                    K::Time => DvKind::Time,
                    K::TextLength => DvKind::TextLength,
                    K::Custom => DvKind::Custom,
                },
                operator: match rule.operator() {
                    O::Between => CompareOp::Between,
                    O::NotBetween => CompareOp::NotBetween,
                    O::Equal => CompareOp::Equal,
                    O::NotEqual => CompareOp::NotEqual,
                    O::GreaterThan => CompareOp::Greater,
                    O::LessThan => CompareOp::Less,
                    O::GreaterOrEqual => CompareOp::GreaterOrEqual,
                    O::LessOrEqual => CompareOp::LessOrEqual,
                },
                error_style: match rule.error_style() {
                    S::Stop => 0,
                    S::Warning => 1,
                    S::Information => 2,
                },
                allow_blank: rule.allow_blank(),
                show_dropdown: !rule.suppress_dropdown(),
                show_input: rule.show_input_message(),
                show_error: rule.show_error_message(),
                prompt_title: message(rule.prompt_title()),
                prompt: message(rule.prompt()),
                error_title: message(rule.error_title()),
                error: message(rule.error()),
                formula1,
                formula2,
            });
        }
    }
    Ok(())
}

fn local_destination(location: &str, sheets: &std::collections::HashSet<&str>) -> bool {
    let Some((qualifier, address)) = location.rsplit_once('!') else {
        return false;
    };
    let Ok(cell) = litchi_sheet::Cell::from_a1(address) else {
        return false;
    };
    if cell.row().get() > 65_535 || cell.column().get() > 255 {
        return false;
    }
    if let Some(quoted) = qualifier
        .strip_prefix('\'')
        .and_then(|name| name.strip_suffix('\''))
    {
        let name = quoted.replace("''", "'");
        name.replace('\'', "''") == quoted && sheets.contains(name.as_str())
    } else {
        !qualifier.contains(['[', ']', '!', '\'']) && sheets.contains(qualifier)
    }
}

/// The notes, data validations, conditional formats, filter
/// and page breaks of one sheet.
fn read_features(
    features: litchi_xls::sheet_features::Features,
    formats: Vec<(
        litchi_xls::sheet_features::ConditionalFormat,
        litchi_xls::sheet_features::VisualDetails,
    )>,
    target: FileFormat,
    index: usize,
    (sheet, storage): (&mut Sheet, &mut SheetStorage),
    parts: &mut litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    use crate::sheet::model::{CfRule, CompareOp, ConditionalFormat, DvKind, Dxf, Validation};
    use litchi_xls::sheet_features::RuleType;
    let location = Location::Sheet { sheet: index };
    for note in features.notes {
        if target == FileFormat::Xlsb {
            // The VML host reproduces show/hide state with a default box.
            // Original OfficeArt shape dimensions and styling can differ.
            recorder.degraded(
                Category::Comments,
                Location::Cell {
                    sheet: index,
                    row: note.row.into(),
                    column: note.column.into(),
                },
                Reason::Approximated,
            )?;
        }
        sheet.comments.push(crate::sheet::model::Comment {
            row: u32::from(note.row),
            column: u32::from(note.column),
            // A note without an author (Excel 4.0, Excel 5.0/95) keeps an
            // empty author.
            author: note.author.unwrap_or_default(),
            text: note.text,
            visible: note.visible,
        });
    }
    for validation in features.validations {
        let formula1 = rendered(validation.formula1.as_deref());
        if validation.formula1.is_some() && formula1.is_none() {
            recorder.dropped(
                Category::DataValidation,
                location,
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        }
        sheet.validations.push(Validation {
            ranges: validation.ranges.iter().map(area).collect(),
            kind: DvKind::from_code(validation.kind),
            operator: CompareOp::from_code(validation.operator),
            error_style: validation.error_style,
            allow_blank: validation.allow_blank,
            show_dropdown: !validation.suppress_dropdown,
            show_input: validation.show_input,
            show_error: validation.show_error,
            prompt_title: validation.prompt_title,
            prompt: validation.prompt,
            error_title: validation.error_title,
            error: validation.error,
            formula1,
            formula2: rendered(validation.formula2.as_deref()),
        });
    }
    for (ordinal, (format, details)) in formats.into_iter().enumerate() {
        let location = Location::SheetObject {
            sheet: index,
            index: ordinal,
        };
        let Some(rule) = format.rule else {
            let reason = if target == FileFormat::Xlsx {
                Reason::FormulaNotTranslatable
            } else {
                Reason::UnreadableSource
            };
            recorder.dropped(Category::ConditionalFormatting, location, reason)?;
            continue;
        };
        let Some(formulas) = rule
            .formulas
            .iter()
            .map(|formula| {
                rendered(Some(formula)).filter(|expr| {
                    target != FileFormat::Xlsx
                        || litchi_sheet::formula::rule::refusal(target, expr).is_none()
                })
            })
            .collect::<Option<Vec<_>>>()
        else {
            recorder.dropped(
                Category::ConditionalFormatting,
                location,
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        };
        let model = match rule.rule_type {
            RuleType::CellIs
                if formulas.len()
                    == if matches!(rule.operator, Some(1 | 2)) {
                        2
                    } else {
                        1
                    } =>
            {
                CfRule::CellIs {
                    operator: CompareOp::from_code(rule.operator.unwrap_or(1).saturating_sub(1)),
                    formulas,
                }
            },
            RuleType::Expression if formulas.len() == 1 => CfRule::Expression(
                formulas
                    .into_iter()
                    .next()
                    .unwrap_or(crate::sheet::formula::Expr::Missing),
            ),
            RuleType::ColorScale | RuleType::DataBar | RuleType::IconSet
                if (target == FileFormat::Xlsx || target == FileFormat::Xlsb)
                    && formulas.is_empty() =>
            {
                let visual = match super::visual::rule(&rule, &details) {
                    Ok(visual) => visual,
                    Err(reason) => {
                        recorder.dropped(Category::ConditionalFormatting, location, reason)?;
                        continue;
                    },
                };
                if target == FileFormat::Xlsb {
                    if let Some(mut group) = crate::sheet::xlsb::visual::to_binary(
                        &visual,
                        &format.ranges.iter().map(area).collect::<Vec<_>>(),
                        rule.stop_if_true,
                    ) {
                        group.rules[0].priority =
                            (sheet.conditional_formats.len() + storage.visuals.len() + 1) as u32;
                        storage.visuals.push(group);
                    } else {
                        recorder.dropped(
                            Category::ConditionalFormatting,
                            location,
                            Reason::NotRepresentable,
                        )?;
                    }
                    continue;
                }
                parts.add_visual_rule(
                    index,
                    sheet.conditional_formats.len(),
                    format.ranges.iter().map(area).collect(),
                    visual,
                    rule.stop_if_true,
                );
                continue;
            },
            RuleType::TopN if formulas.is_empty() => CfRule::Top {
                top: !rule.bottom,
                percent: rule.percent,
                rank: rule.parameter,
            },
            _ => {
                recorder.dropped(
                    Category::ConditionalFormatting,
                    location,
                    Reason::NotYetSupported,
                )?;
                continue;
            },
        };
        let rgb = |value: u32| {
            let [blue, green, red, _] = value.to_le_bytes();
            Color::Rgb(RGBColor::new(red, green, blue))
        };
        let style = Dxf {
            font_color: rule.style.font_color.map(rgb),
            bold: rule.style.bold,
            italic: rule.style.italic,
            strike: rule.style.strike,
            underline: rule.style.underline.map(|underline| match underline {
                0 => Underline::None,
                2 => Underline::Double,
                _ => Underline::Single,
            }),
            fill: rule.style.fill.map(|color| Fill {
                pattern: Pattern::Solid,
                foreground: rgb(color),
                background: rgb(color),
                gradient: false,
            }),
            border: None,
            number_format: None,
        };
        if target == FileFormat::Xlsb {
            storage
                .priorities
                .push((sheet.conditional_formats.len() + storage.visuals.len() + 1) as u32);
        }
        sheet.conditional_formats.push(ConditionalFormat {
            ranges: format.ranges.iter().map(area).collect(),
            rule: model,
            style,
            stop_if_true: rule.stop_if_true,
        });
    }
    if let Some(filter) = features.auto_filter {
        sheet.autofilter = filter.area.as_ref().map(area);
        if target == FileFormat::Xlsb && filter.area.is_none() {
            recorder.dropped(Category::AutoFilters, location, Reason::UnreadableSource)?;
        }
    }
    sheet.page_setup.row_breaks = features
        .row_breaks
        .iter()
        .map(|brk| u32::from(brk.index))
        .collect();
    sheet.page_setup.column_breaks = features
        .column_breaks
        .iter()
        .map(|brk| u32::from(brk.index))
        .collect();
    Ok(())
}

/// The most range comparisons [`resolve_overlapping_merges`] makes once it
/// finds an overlap, which keeps a sheet of many overlapping merges from
/// costing time quadratic in their number.
const MAX_MERGE_OVERLAP_COMPARISONS: u64 = 1 << 26;

/// Keep the merged ranges that overlap no earlier one, in record order, and
/// record each later one that does as dropped.
///
/// Excel and LibreOffice merge cells one range at a time, so a range that
/// overlaps cells an earlier range already merged is not merged; XLSX cannot
/// hold overlapping merges at all.
fn resolve_overlapping_merges(
    merges: Vec<Range>,
    sheet: usize,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<Range>> {
    if !any_overlap(&merges) {
        return Ok(merges);
    }
    let mut kept: Vec<Range> = Vec::new();
    let mut comparisons = 0_u64;
    for range in merges {
        comparisons = comparisons.saturating_add(u64::try_from(kept.len()).unwrap_or(u64::MAX));
        if comparisons > MAX_MERGE_OVERLAP_COMPARISONS {
            return Err(Error::Budget(litchi_core::ResourceLimit {
                resource: litchi_core::Resource::Work,
                observed: comparisons,
                limit: MAX_MERGE_OVERLAP_COMPARISONS,
                scope: std::sync::Arc::from("overlapping merged-range resolution"),
            }));
        }
        if kept.iter().any(|earlier| overlaps(earlier, &range)) {
            recorder.dropped(
                Category::Merges,
                Location::Range {
                    sheet,
                    first_row: range.first_row,
                    first_column: range.first_column,
                    last_row: range.last_row,
                    last_column: range.last_column,
                },
                Reason::NotRepresentable,
            )?;
        } else {
            kept.push(range);
        }
    }
    Ok(kept)
}

fn overlaps(left: &Range, right: &Range) -> bool {
    left.first_row <= right.last_row
        && right.first_row <= left.last_row
        && left.first_column <= right.last_column
        && right.first_column <= left.last_column
}

/// Whether any two of `merges` overlap, by a sweep down the rows that keeps
/// the ranges covering the current row keyed by their first column.
fn any_overlap(merges: &[Range]) -> bool {
    use std::cmp::Reverse;
    use std::collections::{BTreeMap, BinaryHeap};

    let mut order: Vec<&Range> = merges.iter().collect();
    order.sort_unstable_by_key(|range| (range.first_row, range.first_column));
    // First column -> (last column, last row) of a range covering the row.
    let mut active = BTreeMap::<u32, (u32, u32)>::new();
    let mut expiry = BinaryHeap::<Reverse<(u32, u32)>>::new();
    for range in order {
        while let Some(&Reverse((last_row, first_column))) = expiry.peek() {
            if last_row >= range.first_row {
                break;
            }
            expiry.pop();
            active.remove(&first_column);
        }
        // The active ranges are disjoint, so only the one starting nearest
        // to the left of this range's last column can reach into it.
        if active
            .range(..=range.last_column)
            .next_back()
            .is_some_and(|(_, (last_column, _))| *last_column >= range.first_column)
        {
            return true;
        }
        active.insert(range.first_column, (range.last_column, range.last_row));
        expiry.push(Reverse((range.last_row, range.first_column)));
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vba_resource_limits_remain_hard_errors() {
        let options = crate::Options::new();
        let mut recorder = Recorder::new(&options);
        let error = litchi_xls::package::Error::Cfb(litchi_cfb::OleError::LimitExceeded {
            resource: "project stream",
            observed: 2,
            maximum: 1,
        });
        assert!(matches!(
            unreadable_vba(error, &mut recorder),
            Err(Error::Read { .. })
        ));
    }

    #[test]
    fn a_parsed_macro_grid_still_loses_its_kind_in_ods() {
        for has_grid in [true, false] {
            assert!(sheet_kind_finding(
                SheetKind::Macro,
                FileFormat::Ods,
                has_grid
            ));
            assert!(!sheet_kind_finding(
                SheetKind::Worksheet,
                FileFormat::Ods,
                has_grid
            ));
        }
        assert!(!sheet_kind_finding(
            SheetKind::Macro,
            FileFormat::Xlsx,
            true
        ));
        assert!(sheet_kind_finding(
            SheetKind::Macro,
            FileFormat::Xlsx,
            false
        ));
    }
}
