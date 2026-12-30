//! Reads a `litchi_xlsb::Package` into the neutral model.

use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait as _, Worksheet as _};
use litchi_core::{FileFormat, RGBColor};
use litchi_xlsb::package::{PhoneticAlignment, PhoneticString, PhoneticType, SharedString};
use litchi_xlsb::{Package, page_setup::PageSetup as XlsbPageSetup, sheet::FeatureSet};
use std::collections::HashMap;

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::{ErrorValue, text};
use crate::sheet::model::{
    Alignment, Border, BuiltinName, Cell, Color, ColumnInfo, DefinedName, Fill, Font, Formula,
    FormulaKind, HAlign, Line, LineStyle, NameScope, Pattern, Range, RichText, RowInfo, Run,
    Script, Sheet, SheetKind, Underline, VAlign, Value, Visibility, Workbook, Xf,
};

fn argb(color: Option<u32>) -> Color {
    color.map_or(Color::Auto, |value| {
        let [blue, green, red, _] = value.to_le_bytes();
        Color::Rgb(RGBColor::new(red, green, blue))
    })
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

fn font(font: &litchi_xlsb::styles::Font) -> Font {
    Font {
        name: font.name.clone(),
        height: (font.size * 20.0).round().clamp(20.0, 8191.0) as u16,
        bold: font.bold,
        italic: font.italic,
        strike: font.strike,
        underline: if font.underline {
            Underline::Single
        } else {
            Underline::None
        },
        color: argb(font.color),
        ..Font::default()
    }
}

fn font_details(
    source: &litchi_xlsb::Workbook,
    font: &mut Font,
    index: u16,
    objects: &mut litchi_xlsx::authoring::ObjectParts,
) {
    use litchi_xlsx::style::cell_format::Scheme;
    if let Some(details) = source.style_details().font(usize::from(index)) {
        font.family = details.family;
        font.charset = details.charset;
        font.outline = details.effects & 0x10 != 0;
        font.shadow = details.effects & 0x20 != 0;
        font.script = match details.script {
            1 => Script::Superscript,
            2 => Script::Subscript,
            _ => Script::Baseline,
        };
        match details.scheme {
            1 => objects.set_font_scheme(u32::from(index), Scheme::Major),
            2 => objects.set_font_scheme(u32::from(index), Scheme::Minor),
            _ => {},
        }
    }
}

fn phonetic_text(
    base: &str,
    guide: &PhoneticString,
) -> std::result::Result<crate::sheet::model::Phonetic, Reason> {
    // XLSB stores the start of each reading. Its end is the beginning of
    // the next one. Without a first mapping there is no XML range for the
    // unassigned text, even when the whole base string looks plausible.
    if !guide.text.is_empty()
        && guide
            .runs
            .first()
            .is_none_or(|r| r.phonetic_character_index != 0)
    {
        return Err(Reason::NotYetSupported);
    }
    guide
        .validate_ranges(base)
        .map_err(|_| Reason::UnreadableSource)?;
    let end =
        u32::try_from(guide.text.encode_utf16().count()).map_err(|_| Reason::UnreadableSource)?;
    let runs = guide
        .runs
        .iter()
        .enumerate()
        .map(|(i, run)| {
            let start = u32::from(run.base_character_index);
            (
                start,
                start + u32::from(run.base_character_count),
                u32::from(run.phonetic_character_index),
                guide
                    .runs
                    .get(i + 1)
                    .map_or(end, |r| u32::from(r.phonetic_character_index)),
            )
        })
        .collect();
    Ok(crate::sheet::model::Phonetic {
        font: u32::from(guide.font_id),
        text: guide.text.clone(),
        runs,
    })
}

#[derive(Clone)]
struct FormattedText {
    index: u32,
    invalid_runs: bool,
    missing_guide: Option<Reason>,
}

/// A shared item can be referenced across worksheets. Store its runs once,
/// but report malformed formatting at every cell that uses it.
fn formatted_text(
    source: &litchi_xlsb::Workbook,
    rich: &SharedString,
    workbook: &mut Workbook,
    target: FileFormat,
    objects: &mut litchi_xlsx::authoring::ObjectParts,
) -> FormattedText {
    let mut text = RichText::plain(rich.text.clone());
    let index = u32::try_from(workbook.strings.len()).unwrap_or(0);
    let fonts = &mut workbook.styles.fonts;
    let invalid_runs = rich
        .runs
        .iter()
        .any(|r| usize::from(r.font_id) >= fonts.len())
        || (rich.text.as_bytes().iter().any(|&byte| byte >= 0xf0) && rich.text_runs().is_err());
    if !invalid_runs {
        for run in &rich.runs {
            let i = usize::from(run.font_id);
            font_details(source, &mut fonts[i], run.font_id, objects);
            text.runs.push(Run {
                start: u32::from(run.character_index),
                font: u32::from(run.font_id),
            });
        }
    }
    let mut missing_guide = None;
    if let Some(guide) = &rich.phonetic {
        let i = usize::from(guide.font_id);
        if target != FileFormat::Xlsx {
            if !guide.text.is_empty() {
                missing_guide = Some(Reason::NotYetSupported);
            }
        } else if let Some(font) = fonts.get_mut(i) {
            match phonetic_text(&rich.text, guide) {
                Ok(phonetic) => {
                    font_details(source, font, guide.font_id, objects);
                    text.phonetic = Some(phonetic);
                    objects.set_phonetic_format(
                        index,
                        match guide.phonetic_type {
                            PhoneticType::FullWidthKatakana => {
                                litchi_xlsx::PhoneticType::FullWidthKatakana
                            },
                            PhoneticType::HalfWidthKatakana => {
                                litchi_xlsx::PhoneticType::HalfWidthKatakana
                            },
                            PhoneticType::Hiragana => litchi_xlsx::PhoneticType::Hiragana,
                            PhoneticType::NoConversion => litchi_xlsx::PhoneticType::NoConversion,
                        },
                        match guide.alignment {
                            PhoneticAlignment::Left => litchi_xlsx::PhoneticAlignment::Left,
                            PhoneticAlignment::NoControl => {
                                litchi_xlsx::PhoneticAlignment::NoControl
                            },
                            PhoneticAlignment::Center => litchi_xlsx::PhoneticAlignment::Center,
                            PhoneticAlignment::Distributed => {
                                litchi_xlsx::PhoneticAlignment::Distributed
                            },
                        },
                    );
                },
                Err(reason) => missing_guide = Some(reason),
            }
        } else {
            missing_guide = Some(Reason::UnreadableSource);
        }
    }
    workbook.strings.push(text);
    FormattedText {
        index,
        invalid_runs,
        missing_guide,
    }
}

fn line(side: Option<&litchi_xlsb::package::styles::BorderSide>) -> Line {
    side.map_or(Line::default(), |side| Line {
        style: LineStyle::from_code(side.style as u32),
        color: argb(side.color),
    })
}

fn page_setup(setup: XlsbPageSetup) -> crate::sheet::model::PageSetup {
    crate::sheet::model::PageSetup {
        paper_size: setup.paper_size.and_then(|value| u16::try_from(value).ok()),
        scale: setup.scale.and_then(|value| u16::try_from(value).ok()),
        fit_width: setup.fit_width.and_then(|value| u16::try_from(value).ok()),
        fit_height: setup.fit_height.and_then(|value| u16::try_from(value).ok()),
        landscape: setup.landscape,
        margins: setup.margins.map(|margins| {
            [
                margins.left,
                margins.right,
                margins.top,
                margins.bottom,
                margins.header,
                margins.footer,
            ]
        }),
        center_horizontally: setup.center_horizontally,
        center_vertically: setup.center_vertically,
        print_gridlines: setup.print_gridlines,
        print_headings: setup.print_headings,
        fit_to_page: setup.fit_to_page,
        ..crate::sheet::model::PageSetup::default()
    }
}

/// Reads `package` into a workbook.
pub(crate) fn read(
    package: &Package,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<crate::sheet::ir::Model> {
    recorder.track_xlsb_losses();
    let source = package
        .workbook()
        .map_err(|error| Error::read(FileFormat::Xlsb, error))?;
    // A pivot leaves its saved values in the sheet, but loses its cache and view.
    if matches!(target, FileFormat::Xlsx | FileFormat::Xls) {
        let mut previous = None;
        for view in source.pivot_views() {
            let sheet = view.sheet_index();
            if previous != Some(sheet) {
                recorder.dropped(
                    Category::Pivots,
                    Location::Sheet { sheet },
                    Reason::NotYetSupported,
                )?;
                previous = Some(sheet);
            }
        }
        if previous.is_none() && !source.pivot_cache_definitions().is_empty() {
            recorder.dropped(
                Category::Pivots,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
    }
    let mut indexed_operands = Vec::new();
    #[cfg(feature = "ods")]
    let mut storage = Vec::new();
    let mut objects = litchi_xlsx::authoring::ObjectParts::default();
    let mut differentials = None;
    use litchi_xlsx::calculation_properties::Mode;
    objects.set_full_calculation_on_load(
        source
            .calc()
            .opts()
            .contains(litchi_xlsb::calc::Opts::FULL_ON_LOAD),
    );
    objects.set_calculation_mode(match source.calc().mode() {
        litchi_xlsb::calc::Mode::Manual => Mode::Manual,
        litchi_xlsb::calc::Mode::Auto => Mode::Automatic,
        litchi_xlsb::calc::Mode::AutoNoTables => Mode::AutomaticExceptTables,
    });
    let projection = match target {
        FileFormat::Xls => Some(source.project_formulas(litchi_sheet::names::NameOutput::Xls)),
        FileFormat::Xlsx => Some(source.spreadsheetml_formulas_without_tables()),
        FileFormat::Ods => Some(source.spreadsheetml_formulas()),
        _ => None,
    }
    .transpose()
    .map_err(|e| Error::read(FileFormat::Xlsb, e))?;
    let mut workbook = Workbook {
        date1904: source.is_1904_date_system(),
        active_sheet: source.active_catalog_position().unwrap_or(0),
        first_visible_sheet: source.first_catalog_position().unwrap_or(0),
        ..Workbook::default()
    };
    // The converted workbook is authored by litchi.
    workbook.properties.application = Some(litchi_core::producer::NAME.to_owned());
    let styles = source.styles();
    workbook.styles.fonts = styles.fonts.iter().map(font).collect();
    if workbook.styles.fonts.is_empty() {
        workbook.styles.fonts.push(Font::default());
    }
    workbook.styles.number_formats = styles
        .num_fmts
        .iter()
        .filter(|(id, _)| !crate::sheet::numfmt::is_builtin_id(u16::try_from(**id).unwrap_or(0)))
        .map(|(id, code)| (u16::try_from(*id).unwrap_or(0), code.clone()))
        .collect();
    workbook.styles.number_formats.sort();
    workbook.styles.cell_xfs.clear();
    for xf in &styles.cell_xfs {
        let fill = styles
            .fills
            .get(xf.fill_id as usize)
            .map_or(Fill::default(), |fill| Fill {
                pattern: Pattern::from_code(fill.pattern_type),
                foreground: argb(fill.fg_color),
                background: argb(fill.bg_color),
                gradient: false,
            });
        let border =
            styles
                .borders
                .get(xf.border_id as usize)
                .map_or(Border::default(), |border| Border {
                    left: line(border.left.as_ref()),
                    right: line(border.right.as_ref()),
                    top: line(border.top.as_ref()),
                    bottom: line(border.bottom.as_ref()),
                    diagonal: line(border.diagonal.as_ref()),
                    diagonal_up: border.diagonal_up,
                    diagonal_down: border.diagonal_down,
                });
        let alignment = xf
            .alignment
            .as_ref()
            .map_or(Alignment::default(), |alignment| Alignment {
                horizontal: HAlign::from_code(alignment.horizontal as u32),
                vertical: VAlign::from_code(alignment.vertical as u32),
                wrap: alignment.wrap_text,
                shrink: alignment.shrink_to_fit,
                rotation: alignment.rotation,
                indent: alignment.indent,
                reading_order: alignment.text_direction,
            });
        // A format code equal to a built-in one keeps the built-in id.
        let number_format = u16::try_from(xf.num_fmt_id).unwrap_or(0);
        let number_format = styles
            .num_fmts
            .get(&xf.num_fmt_id)
            .filter(|_| !crate::sheet::numfmt::is_builtin_id(number_format))
            .and_then(|code| {
                (0..50).find(|id| crate::sheet::numfmt::builtin_code(*id) == Some(code.as_str()))
            })
            .unwrap_or(number_format);
        let model = Xf {
            font: xf
                .font_id
                .min(u32::try_from(workbook.styles.fonts.len() - 1).unwrap_or(0)),
            number_format,
            fill: intern(&mut workbook.styles.fills, fill),
            border: intern(&mut workbook.styles.borders, border),
            alignment,
            ..Xf::default()
        };
        workbook.styles.cell_xfs.push(model);
    }
    if workbook.styles.cell_xfs.is_empty() {
        workbook.styles.cell_xfs.push(Xf::default());
    }
    let xf_count = u32::try_from(workbook.styles.cell_xfs.len()).unwrap_or(1);
    let mut shared_rich = HashMap::new();
    // Table owners are worksheet ordinals in workbook order. Findings use
    // tab positions, which also count chart sheets.
    let mut tables = source.structured_tables().iter().peekable();
    for tab in source.sheets() {
        let index = tab.position().get();
        let location = Location::Sheet { sheet: index };
        if let Some(position) = tab.worksheet_position() {
            let mut found = false;
            while tables
                .next_if(|(owner, _)| *owner == position.get())
                .is_some()
            {
                found = true;
            }
            if found {
                recorder.dropped(Category::WorksheetTables, location, Reason::NotYetSupported)?;
            }
        }
        #[cfg(feature = "ods")]
        if target == FileFormat::Ods {
            storage.push(crate::sheet::model::SheetStorage::default());
        }
        let mut sheet = Sheet::new(tab.name());
        sheet.visibility = match tab.state() {
            litchi_xlsb::sheet::State::Hidden => Visibility::Hidden,
            litchi_xlsb::sheet::State::VeryHidden => Visibility::VeryHidden,
            _ => Visibility::Visible,
        };
        sheet.kind = match tab.kind() {
            litchi_xlsb::sheet::Kind::Chart => SheetKind::Chart,
            litchi_xlsb::sheet::Kind::Dialog => SheetKind::Dialog,
            litchi_xlsb::sheet::Kind::Macro | litchi_xlsb::sheet::Kind::IntlMacro => {
                SheetKind::Macro
            },
            _ => SheetKind::Worksheet,
        };
        let grid = tab.worksheet_position().map_or(Ok(None), |_| {
            projection
                .as_ref()
                .map_or_else(|| source.grid(index), |p| p.grid(index))
        });
        let Ok(Some(grid)) = grid else {
            if target == FileFormat::Ods
                && let Some(position) = tab.worksheet_position()
            {
                // If another worksheet feature prevented loading the grid,
                // the separate sparkline projection can still report a loss.
                match source.sparklines(position.get()) {
                    Ok(groups) if groups.has_block() => {
                        recorder.dropped(Category::Sparklines, location, Reason::NotYetSupported)?
                    },
                    Err(_) => recorder.degraded(
                        Category::Sparklines,
                        location,
                        Reason::UnreadableSource,
                    )?,
                    _ => {},
                }
            }
            if sheet.kind == SheetKind::Worksheet {
                recorder.dropped(Category::Cells, location, Reason::UnreadableSource)?;
            } else {
                recorder.dropped(Category::SheetKinds, location, Reason::NotYetSupported)?;
            }
            workbook.sheets.push(sheet);
            continue;
        };
        let worksheet = grid.worksheet();
        if worksheet.has_what_if_tables() {
            recorder.degraded(Category::Formulas, location, Reason::CachedValueOnly)?;
        }
        if worksheet.sparkline_groups().is_some() {
            recorder.dropped(Category::Sparklines, location, Reason::NotYetSupported)?;
        }
        if worksheet.scenarios().is_some() {
            recorder.dropped(Category::Scenarios, location, Reason::NotYetSupported)?;
        }
        let page_features = source
            .sheet_features(index, FeatureSet::PAGE_SETUP)
            .map_err(|error| Error::read(FileFormat::Xlsb, error))?;
        crate::sheet::model::project_first_page(
            &mut objects,
            index,
            page_features.starting_page_number,
            recorder,
        )?;
        if let Some(setup) = page_features.page_setup {
            sheet.page_setup = page_setup(setup);
        }
        if matches!(target, FileFormat::Xlsx | FileFormat::Xls) {
            // Calc can retain portrait paper dimensions on a landscape
            // binary sheet, then swap them when opening the XML counterpart.
            if target == FileFormat::Xlsx && sheet.page_setup.landscape == Some(true) {
                recorder.degraded(Category::PrintSettings, location, Reason::Approximated)?;
            }
            match source.sheet_print_content(index) {
                Ok(content) => {
                    if content.alternate_setup {
                        recorder.dropped(
                            Category::PrintSettings,
                            location,
                            Reason::NotYetSupported,
                        )?;
                    }
                    if content.alternate_sections {
                        recorder.dropped(
                            Category::HeadersFooters,
                            location,
                            Reason::NotYetSupported,
                        )?;
                    }
                    if let Some(sections) = content.sections {
                        let (header, footer) = crate::sheet::model::repeating_sections(
                            sections.odd_header(),
                            sections.odd_footer(),
                            false,
                            location,
                            recorder,
                        )?;
                        if sections.has_custom_layout()
                            || !header
                                .as_deref()
                                .into_iter()
                                .chain(footer.as_deref())
                                .all(litchi_sheet::print::Settings::valid_raw_text)
                        {
                            recorder.dropped(
                                Category::HeadersFooters,
                                location,
                                Reason::NotYetSupported,
                            )?;
                        } else if header.is_some() || footer.is_some() {
                            sheet.page_setup.header = header;
                            sheet.page_setup.footer = footer;
                            recorder.converted(Category::HeadersFooters, 1);
                        }
                    }
                },
                Err(
                    litchi_xlsb::package::PackageError::InvalidFormat(_)
                    | litchi_xlsb::package::PackageError::Wire(
                        litchi_xlsb::raw::Error::InvalidUtf16 { .. }
                        | litchi_xlsb::raw::Error::Truncated { .. }
                        | litchi_xlsb::raw::Error::Trailing { .. },
                    ),
                ) => recorder.dropped(
                    Category::HeadersFooters,
                    location,
                    Reason::UnreadableSource,
                )?,
                Err(error) => return Err(Error::read(FileFormat::Xlsb, error)),
            }
        }
        for cell in worksheet.cells() {
            let Ok(cell) = cell else {
                recorder.dropped(Category::Cells, location, Reason::UnreadableSource)?;
                continue;
            };
            let row = cell.row() - 1;
            let column = cell.column() - 1;
            if target == FileFormat::Xlsx && cell.show_phonetic() {
                objects.show_phonetic(index, row, column);
            }
            let plain = |value: &CellValue, strings: &mut Vec<RichText>| match value {
                CellValue::Empty | CellValue::Formula { .. } => Value::Blank,
                CellValue::Bool(flag) => Value::Bool(*flag),
                CellValue::Int(number) => Value::Number(*number as f64),
                CellValue::Float(number) | CellValue::DateTime(number) => Value::Number(*number),
                CellValue::String(text) => {
                    strings.push(RichText::plain(text.clone()));
                    Value::Text(u32::try_from(strings.len() - 1).unwrap_or(0))
                },
                CellValue::Error(text) => {
                    ErrorValue::from_text(text).map_or(Value::Blank, Value::Error)
                },
            };
            let (value, formula) = match cell.value() {
                CellValue::Formula {
                    formula,
                    cached_value,
                    is_array,
                    array_range,
                } => {
                    let value = cached_value
                        .as_deref()
                        .map_or(Value::Blank, |cached| plain(cached, &mut workbook.strings));
                    let range = array_range.as_deref().and_then(Range::parse);
                    let anchor = range
                        .is_none_or(|range| (range.first_row, range.first_column) == (row, column));
                    let kind = match (is_array, range) {
                        (true, Some(range)) => FormulaKind::Array(range),
                        (true, None) => FormulaKind::Array(Range::cell(row, column)),
                        _ => FormulaKind::Normal,
                    };
                    let parsed = if *is_array && !anchor {
                        None
                    } else {
                        let parsed = text::parse(formula).ok().map(|expr| Formula {
                            expr: text::clean_rendered(expr).whole_lines(),
                            kind,
                        });
                        if parsed.is_none() {
                            crate::sheet::names::lost_formula(
                                recorder,
                                Location::Cell {
                                    sheet: index,
                                    row,
                                    column,
                                },
                                &value,
                            )?;
                        }
                        parsed
                    };
                    (value, parsed.map(Box::new))
                },
                CellValue::String(_) if cell.formula_resolution_status().is_none() => {
                    let key = cell.shared_string_index();
                    let rich = cell
                        .rich_string()
                        .or_else(|| key.and_then(|i| source.shared_strings().get(i)));
                    let value = if let Some(rich) =
                        rich.filter(|item| !item.runs.is_empty() || item.phonetic.is_some())
                    {
                        let mut project =
                            || formatted_text(source, rich, &mut workbook, target, &mut objects);
                        let projected = match key {
                            Some(i) => shared_rich.entry(i).or_insert_with(project).clone(),
                            None => project(),
                        };
                        let location = Location::Cell {
                            sheet: index,
                            row,
                            column,
                        };
                        if projected.invalid_runs {
                            recorder.degraded(
                                Category::CharacterFormatting,
                                location,
                                Reason::UnreadableSource,
                            )?;
                        }
                        if let Some(reason) = projected.missing_guide {
                            recorder.dropped(Category::CharacterFormatting, location, reason)?;
                        }
                        Value::Text(projected.index)
                    } else {
                        plain(cell.value(), &mut workbook.strings)
                    };
                    (value, None)
                },
                other => {
                    let value = plain(other, &mut workbook.strings);
                    if cell.formula_resolution_status().is_some() {
                        crate::sheet::names::lost_formula(
                            recorder,
                            Location::Cell {
                                sheet: index,
                                row,
                                column,
                            },
                            &value,
                        )?;
                    }
                    (value, None)
                },
            };
            let formula = if target == FileFormat::Xlsx {
                if let Some(tree) = formula {
                    objects.push_cell_formula(index, sheet.cells.len(), *tree);
                }
                None
            } else {
                formula
            };
            #[cfg(feature = "ods")]
            let formula = if target == FileFormat::Ods {
                let mut formula = formula;
                crate::sheet::ods::prepare_formula(
                    &mut storage[index],
                    row,
                    column,
                    &value,
                    &mut formula,
                );
                formula
            } else {
                formula
            };
            sheet.cells.push(Cell {
                row,
                column,
                xf: cell.style_id().min(xf_count - 1),
                value,
                formula,
            });
        }
        sheet.normalize();
        sheet.merges = worksheet
            .merged_cells()
            .iter()
            .map(|merge| {
                Range::new(
                    merge.row_first,
                    merge.col_first,
                    merge.row_last,
                    merge.col_last,
                )
            })
            .collect();
        for column in worksheet.column_infos() {
            let info = ColumnInfo {
                first: column.first_column,
                last: column.last_column,
                width: Some(column.width),
                hidden: column.hidden,
                outline: column.outline_level,
                collapsed: column.collapsed,
                xf: (column.style_id != 0).then(|| column.style_id.min(xf_count - 1)),
            };
            match sheet.columns.last_mut() {
                Some(last)
                    if last.last + 1 == info.first
                        && ColumnInfo {
                            first: info.first,
                            last: info.first,
                            ..*last
                        } == info =>
                {
                    last.last = info.last;
                },
                _ => sheet.columns.push(info),
            }
        }
        // XLSB resolves overlaps to the first record. The SpreadsheetML
        // writer resolves them to the last, then emits disjoint spans.
        if target == FileFormat::Xlsx && sheet.columns.windows(2).any(|w| w[0].last >= w[1].first) {
            sheet.columns.reverse();
        }
        for row in worksheet.row_infos() {
            let info = RowInfo {
                height: row.height.map(|height| (height * 20.0).round() as u16),
                hidden: row.hidden,
                outline: row.outline_level,
                collapsed: row.collapsed,
                xf: row
                    .style_id
                    .filter(|style| *style != 0)
                    .map(|style| style.min(xf_count - 1)),
            };
            if info != RowInfo::default() {
                sheet.rows.insert(row.row, info);
            }
        }
        let resolved = package
            .edit_hyperlinks()
            .and_then(|edit| edit.hyperlinks(index))
            .unwrap_or_else(|_| worksheet.hyperlinks().to_vec());
        for link in &resolved {
            sheet.hyperlinks.push(crate::sheet::model::Hyperlink {
                range: Range::new(link.row_first, link.col_first, link.row_last, link.col_last),
                target: link.target.clone(),
                location: link.location.clone(),
                display: link.display.clone(),
                tooltip: link.tooltip.clone(),
            });
        }
        for comment in worksheet.comments() {
            sheet.comments.push(crate::sheet::model::Comment {
                row: comment.row,
                column: comment.col,
                author: comment.author.clone(),
                text: comment.text.clone(),
                visible: false,
            });
        }
        if !sheet.comments.is_empty() {
            crate::sheet::model::place_notes(
                &mut sheet,
                index,
                source.note_boxes(index),
                &mut objects,
            );
        }
        if projection.is_some() {
            super::rules::read(
                worksheet,
                index,
                target,
                &mut objects,
                &mut sheet,
                (source, &mut differentials),
                recorder,
            )?;
        } else {
            if !worksheet.data_validations().is_empty() {
                recorder.dropped(Category::DataValidation, location, Reason::NotYetSupported)?;
            }
            if !worksheet.conditional_formattings().is_empty() {
                recorder.dropped(
                    Category::ConditionalFormatting,
                    location,
                    Reason::NotYetSupported,
                )?;
            }
        }
        if worksheet.auto_filter().is_some() {
            recorder.dropped(Category::AutoFilters, location, Reason::NotYetSupported)?;
        }
        if let Some(view) = worksheet.views().first() {
            sheet.view = crate::sheet::xlsx::read::read_view(view);
        }
        workbook.sheets.push(sheet);
    }
    let native_entries;
    let entries = if let Some(p) = &projection {
        for drawing in source.sheet_drawings() {
            if target == FileFormat::Xlsx && drawing.drawing.anchors.iter().any(|anchor| {
                !matches!(&anchor.object, litchi_xlsb::package::drawing::Object::GraphicFrame(frame) if frame.is_chart())
            }) {
                recorder.dropped(Category::Shapes, Location::Sheet {sheet: drawing.sheet_index}, Reason::NotYetSupported)?;
            }
            for index in 0..drawing.charts.len() {
                recorder.dropped(
                    Category::Charts,
                    Location::SheetObject {
                        sheet: drawing.sheet_index,
                        index,
                    },
                    Reason::NotYetSupported,
                )?;
            }
        }
        p.definitions()
    } else {
        native_entries = source
            .defined_name_entries()
            .map_err(|error| Error::read(FileFormat::Xlsb, error))?;
        &native_entries
    };
    let mut books = super::external::Books::default();
    for (index, entry) in entries.iter().enumerate() {
        if entry.formula_binding {
            continue;
        }
        let mut formula = entry
            .formula
            .as_deref()
            .and_then(|formula| text::parse(formula).ok())
            .map(|expr| text::clean_rendered(expr).whole_lines());
        if formula.is_none() {
            recorder.dropped(
                Category::DefinedNames,
                Location::DefinedName { index },
                Reason::UnreadableSource,
            )?;
            continue;
        }
        if target == FileFormat::Xlsx
            && let Some(expr) = &mut formula
            && books.bind(source, &mut workbook.external_books, expr)
        {
            recorder.degraded(
                Category::ExternalLinks,
                Location::DefinedName { index },
                Reason::NotYetSupported,
            )?;
        }
        let builtin = entry
            .built_in
            .then(|| BuiltinName::from_name(&entry.name))
            .flatten();
        let definition = DefinedName {
            name: builtin.map_or_else(|| entry.name.clone(), |b| b.name().to_owned()),
            builtin,
            scope: entry.scope.map_or(NameScope::Workbook, NameScope::Sheet),
            hidden: entry.hidden,
            function: false,
            comment: entry.comment.clone(),
            formula,
        };
        if let Some(p) = &projection {
            let plan = p.projection();
            let declaration = plan.declaration(index).expect("known BrtName ordinal");
            if let Some(operand) = declaration.indexed_operand() {
                indexed_operands.push((workbook.names.len(), operand.to_owned()));
            }
            super::super::names::publish(
                &mut workbook,
                &plan.table().entries()[index],
                declaration,
                definition,
                recorder,
            )?;
        } else {
            workbook.names.push(definition);
            recorder.published_name(index, workbook.names.len());
        }
    }
    let mut model = crate::sheet::ir::Model::from(workbook);
    model.indexed_operands = indexed_operands;
    #[cfg(feature = "ods")]
    {
        model.storage = storage;
    }
    model.objects = objects;
    Ok(model)
}
