//! Builds an XLSB package from the neutral model with the `litchi-xlsb`
//! builder, then applies cell formats and sheet states with its package
//! edits.

use litchi_core::sheet::CellValue;
use litchi_core::{FileFormat, RGBColor};
use litchi_xlsb::Package;
use litchi_xlsb::builder::{Builder, ColumnSpan, Worksheet};
use litchi_xlsb::cell_values::{BorderLine, Format, Reference};
use litchi_xlsb::package::formula::text::BuilderContext;
use litchi_xlsb::package::styles::{
    Border as XlsbBorder, BorderSide as XlsbBorderSide, BorderStyle as XlsbBorderStyle,
};
use litchi_xlsb::package::styles_table::{Fill as XlsbFill, Font as XlsbFont};
use litchi_xlsb::styles::{self, CellFormat};
use std::collections::{BTreeMap, HashMap, HashSet};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::text;
use crate::sheet::model::{
    Color, FormulaKind, Line, LineStyle, NameScope, Pane, Pattern, Underline, Value, Visibility,
    Workbook, Xf,
};

/// Formula text the XLSB compiler accepts: whole rows and columns become
/// explicit areas.
fn xlsb_text(expr: &crate::sheet::formula::Expr) -> String {
    use crate::sheet::formula::{CellRef, Expr, MAX_COLUMN, MAX_ROW, Target};
    let mut whole_axis = false;
    expr.walk(&mut |node| {
        whole_axis |= matches!(node, Expr::Reference(reference) if matches!(reference.target, Target::Columns(..) | Target::Rows(..)));
    });
    if !whole_axis {
        return text::print(expr);
    }
    let mut expr = expr.clone();
    expr.walk_mut(&mut |node| {
        if let Expr::Reference(reference) = node {
            reference.target = match reference.target {
                Target::Columns(first, last) => Target::Area(
                    CellRef::new(0, first.column, true, first.column_absolute),
                    CellRef::new(MAX_ROW, last.column, true, last.column_absolute),
                ),
                Target::Rows(first, last) => Target::Area(
                    CellRef::new(first.row, 0, first.row_absolute, true),
                    CellRef::new(last.row, MAX_COLUMN, last.row_absolute, true),
                ),
                other => other,
            };
        }
    });
    text::print(&expr)
}

/// The most cells whose formats are applied per sheet.
const MAX_FORMATTED_CELLS: usize = 20_000;

fn write_error(error: litchi_xlsb::package::error::Error) -> Error {
    Error::write(FileFormat::Xlsb, error)
}

/// The ARGB value of a colour, resolving palette and theme colours.
fn argb(workbook: &Workbook, color: &Color) -> Option<u32> {
    let rgb = match color {
        Color::Auto => return None,
        Color::Rgb(rgb) => *rgb,
        Color::Indexed(index) => {
            let index = usize::from(*index);
            if index >= 64 {
                return None;
            }
            workbook
                .palette
                .as_ref()
                .and_then(|palette| {
                    index
                        .checked_sub(8)
                        .and_then(|slot| palette.get(slot))
                        .copied()
                })
                .or_else(|| crate::sheet::numfmt::default_color(index))?
        },
        Color::Theme { slot, tint } => {
            let base = workbook
                .theme_colors
                .as_ref()
                .and_then(|colors| colors.get(usize::from(*slot)).copied())
                .or_else(|| {
                    crate::sheet::numfmt::DEFAULT_THEME
                        .get(usize::from(*slot))
                        .map(|(r, g, b)| RGBColor::new(*r, *g, *b))
                })?;
            crate::sheet::numfmt::apply_tint(base, *tint)
        },
    };
    Some(u32::from_le_bytes([rgb.b, rgb.g, rgb.r, 0xFF]))
}

fn border_line(workbook: &Workbook, line: &Line) -> Option<BorderLine> {
    (line.style != LineStyle::None).then(|| BorderLine {
        style: styles::BorderStyle::from_u8(line.style.code()),
        color: argb(workbook, &line.color),
    })
}

/// The cell format of an XF, and whether it lost anything.
fn format(workbook: &Workbook, xf: &Xf) -> (Format, bool) {
    let styles = &workbook.styles;
    let font = styles
        .fonts
        .get(xf.font as usize)
        .cloned()
        .unwrap_or_default();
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
    let mut lossy = font.outline
        || font.shadow
        || font.script != crate::sheet::model::Script::Baseline
        || !matches!(font.underline, Underline::None | Underline::Single)
        || !matches!(fill.pattern, Pattern::None | Pattern::Solid)
        || fill.gradient
        || border.diagonal.style != LineStyle::None
        || !xf.locked
        || xf.hidden;
    let mut format = Format::default();
    format.bold = Some(font.bold);
    format.italic = Some(font.italic);
    format.strike = Some(font.strike);
    format.underline = Some(font.underline != Underline::None);
    format.font_size = Some(f64::from(font.height) / 20.0);
    format.font_name = Some(font.name.clone());
    format.font_color = Some(argb(workbook, &font.color));
    if fill.pattern != Pattern::None {
        let color = argb(workbook, &fill.foreground);
        lossy |= color.is_none();
        format.fill = Some(color);
    }
    format.border_top = Some(border_line(workbook, &border.top));
    format.border_bottom = Some(border_line(workbook, &border.bottom));
    format.border_left = Some(border_line(workbook, &border.left));
    format.border_right = Some(border_line(workbook, &border.right));
    if xf.number_format != 0 {
        format.number_format = styles.number_format_code(xf.number_format);
        lossy |= format.number_format.is_none();
    }
    let alignment = &xf.alignment;
    format.horizontal = Some(styles::HorizontalAlignment::from_u8(
        alignment.horizontal.code(),
    ));
    format.vertical = Some(styles::VerticalAlignment::from_u8(
        alignment.vertical.code(),
    ));
    format.wrap_text = Some(alignment.wrap);
    format.rotation = Some(alignment.rotation);
    format.indent = Some(alignment.indent);
    format.shrink_to_fit = Some(alignment.shrink);
    (format, lossy)
}

fn register_styles(
    workbook: &Workbook,
    builder: &mut Builder,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u32>> {
    let mut references = BTreeMap::new();
    for (sheet, value) in workbook.sheets.iter().enumerate() {
        for column in &value.columns {
            if let Some(xf) = column.xf {
                references.entry(xf).or_insert(Location::Column {
                    sheet,
                    column: column.first,
                });
            }
        }
    }
    let mut indexes = vec![0; workbook.styles.cell_xfs.len()];
    for (xf_index, location) in references {
        if xf_index == 0 {
            continue;
        }
        let Some(xf) = workbook.styles.cell_xfs.get(xf_index as usize) else {
            recorder.degraded(Category::CellStyles, location, Reason::UnreadableSource)?;
            continue;
        };
        let font = workbook
            .styles
            .fonts
            .get(xf.font as usize)
            .cloned()
            .unwrap_or_default();
        let font_id = builder.styles_mut().intern_font(XlsbFont {
            name: font.name,
            size: f64::from(font.height) / 20.0,
            color: argb(workbook, &font.color),
            bold: font.bold,
            italic: font.italic,
            underline: !matches!(font.underline, Underline::None),
            strike: font.strike,
        }) as u32;
        let fill_model = workbook
            .styles
            .fills
            .get(xf.fill as usize)
            .cloned()
            .unwrap_or_default();
        let pattern = Pattern::ALL
            .iter()
            .position(|held| *held == fill_model.pattern)
            .unwrap_or(0) as u32;
        let fill_id = builder.styles_mut().intern_fill(XlsbFill {
            pattern_type: pattern,
            fg_color: argb(workbook, &fill_model.foreground),
            bg_color: argb(workbook, &fill_model.background),
        }) as u32;
        let border_model = workbook
            .styles
            .borders
            .get(xf.border as usize)
            .copied()
            .unwrap_or_default();
        let side = |line: Line| {
            (line.style != LineStyle::None).then(|| XlsbBorderSide {
                style: XlsbBorderStyle::from_u8(line.style.code()),
                color: argb(workbook, &line.color),
            })
        };
        let border_id = builder.styles_mut().intern_border(XlsbBorder {
            top: side(border_model.top),
            bottom: side(border_model.bottom),
            left: side(border_model.left),
            right: side(border_model.right),
            diagonal: side(border_model.diagonal),
            vertical: None,
            horizontal: None,
            diagonal_down: border_model.diagonal_down,
            diagonal_up: border_model.diagonal_up,
        }) as u32;
        let alignment = &xf.alignment;
        let cell = CellFormat {
            font_id,
            fill_id,
            border_id,
            num_fmt_id: if xf.number_format < 164 {
                u32::from(xf.number_format)
            } else {
                recorder.degraded(Category::NumberFormats, location, Reason::NotYetSupported)?;
                0
            },
            alignment: Some(styles::Alignment {
                horizontal: styles::HorizontalAlignment::from_u8(alignment.horizontal.code()),
                vertical: styles::VerticalAlignment::from_u8(alignment.vertical.code()),
                rotation: alignment.rotation,
                indent: alignment.indent,
                text_direction: alignment.reading_order,
                wrap_text: alignment.wrap,
                shrink_to_fit: alignment.shrink,
            }),
        };
        let (_, lossy) = format(workbook, xf);
        if lossy || !xf.locked || xf.hidden || xf.quote_prefix {
            recorder.degraded(Category::CellStyles, location, Reason::Approximated)?;
        }
        indexes[xf_index as usize] = builder.styles_mut().add_cell_xf(cell) as u32;
    }
    Ok(indexes)
}

fn cell_value(workbook: &Workbook, value: &Value) -> CellValue {
    match value {
        Value::Blank => CellValue::Empty,
        Value::Number(number) => CellValue::Float(*number),
        Value::Text(index) => CellValue::String(
            workbook
                .strings
                .get(*index as usize)
                .map(|text| text.text.clone())
                .unwrap_or_default(),
        ),
        Value::Bool(flag) => CellValue::Bool(*flag),
        Value::Error(error) => CellValue::Error(error.text().to_owned()),
    }
}

/// The XLSB compiler cannot bind a sheet-local name operand. Track the
/// definitions that depend on one, including aliases and cycles, by ordinal.
#[derive(Default)]
struct NameBindings {
    global: HashMap<String, usize>,
    local: HashMap<u32, HashMap<String, usize>>,
    unavailable: HashSet<usize>,
}

impl NameBindings {
    fn insert(&mut self, index: usize, name: &str, sheet: Option<u32>) {
        if let Some(sheet) = sheet {
            self.local
                .entry(sheet)
                .or_default()
                .insert(name.to_lowercase(), index);
            self.unavailable.insert(index);
        } else {
            self.global.insert(name.to_lowercase(), index);
        }
    }

    /// Visit the definitions reachable in one expression. Explicitly scoped
    /// operands cannot be compiled even if their definitions are missing.
    fn references(
        &self,
        expr: &crate::sheet::formula::Expr,
        sheet: Option<u32>,
        mut visit: impl FnMut(usize),
    ) -> bool {
        use crate::sheet::formula::{Expr, Function, SheetScope};
        let mut qualified = false;
        expr.walk(&mut |node| {
            if let Expr::Name(name) | Expr::Call(Function::Custom(name), _) = node {
                match &name.scope {
                    SheetScope::Local => {
                        let key = name.name.to_lowercase();
                        if let Some(index) = sheet
                            .and_then(|s| self.local.get(&s))
                            .and_then(|locals| locals.get(&key))
                            .or_else(|| self.global.get(&key))
                        {
                            visit(*index);
                        }
                    },
                    SheetScope::Sheet(_) => qualified = true,
                    _ => {},
                }
            }
        });
        qualified
    }

    fn propagate(&mut self, dependents: &[Vec<usize>]) {
        let mut pending: Vec<_> = self.unavailable.iter().copied().collect();
        while let Some(index) = pending.pop() {
            for &dependent in &dependents[index] {
                if self.unavailable.insert(dependent) {
                    pending.push(dependent);
                }
            }
        }
    }

    fn cannot_bind(&self, expr: &crate::sheet::formula::Expr, sheet: u32) -> bool {
        let mut lost = false;
        self.references(expr, Some(sheet), |i| lost |= self.unavailable.contains(&i)) || lost
    }
}

/// Writes `workbook` as an XLSB package.
pub(crate) fn write(workbook: &Workbook, recorder: &mut Recorder<'_>) -> Result<Package> {
    let names: Vec<String> = workbook
        .sheets
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect();
    let mut context = BuilderContext::new(names);
    let mut builder = Builder::new();
    let style_indexes = register_styles(workbook, &mut builder, recorder)?;
    builder.set_date_system(workbook.date1904);
    // Names first: the builder's name table order is the compile context.
    let mut definitions = Vec::new();
    for (index, name) in workbook.names.iter().enumerate() {
        let Some(formula) = &name.formula else {
            continue;
        };
        let display = match name.builtin {
            Some(builtin) => format!("_xlnm.{}", builtin.name()),
            None => name.name.clone(),
        };
        let sheet = match name.scope {
            NameScope::Workbook => None,
            NameScope::Sheet(sheet) => u32::try_from(sheet).ok(),
        };
        definitions.push((index, display, sheet, formula, name.hidden));
    }
    let mut bindings = NameBindings::default();
    let mut dependents = vec![Vec::new(); workbook.names.len()];
    for (index, display, sheet, _, _) in &definitions {
        bindings.insert(*index, display, *sheet);
        context.add_defined_name(display.clone(), *sheet);
    }
    for (index, display, sheet, formula, hidden) in &definitions {
        if bindings.references(formula, *sheet, |dependency| {
            dependents[dependency].push(*index)
        }) {
            bindings.unavailable.insert(*index);
        }
        let tokens = match context.compile(&xlsb_text(formula), sheet.unwrap_or(0)) {
            Ok(parsed) if parsed.rgcb.is_empty() => parsed.rgce,
            _ => {
                recorder.dropped(
                    Category::DefinedNames,
                    Location::DefinedName { index: *index },
                    Reason::FormulaNotTranslatable,
                )?;
                bindings.unavailable.insert(*index);
                vec![0x1C, 0x17]
            },
        };
        let builtin = workbook.names[*index].builtin;
        let wire_name = builtin.map_or(display.as_str(), |name| name.name());
        let definition = litchi_xlsb::named_ranges::Definition::new(wire_name.to_owned(), *sheet)
            .with_formula(tokens)
            .with_hidden(*hidden);
        if builtin.is_some() {
            builder.add_builtin_named_range(definition);
        } else {
            builder.add_named_range(definition);
        }
    }
    bindings.propagate(&dependents);
    let mut styled: Vec<Vec<(u32, u32, u32)>> = Vec::new();
    for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
        if sheet.kind != crate::sheet::model::SheetKind::Worksheet {
            recorder.degraded(
                Category::SheetKinds,
                Location::Sheet { sheet: sheet_index },
                Reason::NotYetSupported,
            )?;
        }
        let mut target = Worksheet::new(sheet.name.clone());
        let mut cells_styled = Vec::new();
        let current = u32::try_from(sheet_index).unwrap_or(0);
        for cell in &sheet.cells {
            let location = Location::Cell {
                sheet: sheet_index,
                row: cell.row,
                column: cell.column,
            };
            let plain = cell_value(workbook, &cell.value);
            if let Some(formula) = &cell.formula {
                let text = xlsb_text(&formula.expr);
                if bindings.cannot_bind(&formula.expr, current) {
                    if matches!(cell.value, Value::Blank) {
                        recorder.dropped(
                            Category::Formulas,
                            location,
                            Reason::FormulaNotTranslatable,
                        )?;
                    } else {
                        recorder.degraded(Category::Formulas, location, Reason::CachedValueOnly)?;
                    }
                    target.set_cell(cell.row, cell.column, plain);
                } else if context.compile(&text, current).is_err() {
                    recorder.degraded(
                        Category::Formulas,
                        location,
                        Reason::FormulaNotTranslatable,
                    )?;
                    target.set_cell(cell.row, cell.column, plain);
                } else {
                    match &formula.kind {
                        FormulaKind::Normal => target.set_cell(
                            cell.row,
                            cell.column,
                            CellValue::Formula {
                                formula: text,
                                cached_value: (!matches!(cell.value, Value::Blank))
                                    .then(|| Box::new(plain)),
                                is_array: false,
                                array_range: None,
                            },
                        ),
                        FormulaKind::Array(range) => {
                            if !matches!(cell.value, Value::Blank | Value::Number(0.0)) {
                                // The builder writes array formulas without
                                // their cached results.
                                recorder.degraded(
                                    Category::Calculation,
                                    location,
                                    Reason::Approximated,
                                )?;
                            }
                            if target
                                .set_array_formula(
                                    range.first_row,
                                    range.first_column,
                                    range.last_row,
                                    range.last_column,
                                    &text,
                                )
                                .is_err()
                            {
                                recorder.degraded(
                                    Category::Formulas,
                                    location,
                                    Reason::FormulaNotTranslatable,
                                )?;
                                target.set_cell(cell.row, cell.column, plain);
                            }
                        },
                    }
                    recorder.converted(Category::Formulas, 1);
                }
            } else if !matches!(cell.value, Value::Blank) {
                if let Value::Text(index) = cell.value
                    && workbook
                        .strings
                        .get(index as usize)
                        .is_some_and(|text| !text.runs.is_empty())
                {
                    recorder.degraded(
                        Category::CharacterFormatting,
                        location,
                        Reason::NotYetSupported,
                    )?;
                }
                target.set_cell(cell.row, cell.column, plain);
            } else if cell.xf != 0 {
                target.set_cell(cell.row, cell.column, CellValue::Empty);
            }
            if cell.xf != 0 {
                cells_styled.push((cell.row, cell.column, cell.xf));
            }
        }
        recorder.converted(Category::Cells, sheet.cells.len() as u64);
        for merge in &sheet.merges {
            target.add_merged_cell(litchi_xlsb::merged_cells::MergedCell::new(
                merge.first_row,
                merge.last_row,
                merge.first_column,
                merge.last_column,
            ));
        }
        for column in &sheet.columns {
            if column.first <= 16_383 && (column.width.is_some() || column.hidden) {
                target.set_column_span_with(
                    column.first,
                    column.last.min(16_383),
                    ColumnSpan {
                        width: column.width,
                        hidden: column.hidden,
                        outline_level: column.outline,
                        collapsed: column.collapsed,
                        style_id: column
                            .xf
                            .and_then(|xf| style_indexes.get(xf as usize).copied())
                            .unwrap_or(0),
                        ..ColumnSpan::default()
                    },
                );
            }
        }
        for (row, info) in &sheet.rows {
            if let Some(height) = info.height {
                target.set_row_height(*row, f64::from(height) / 20.0);
            }
            if info.hidden {
                target.set_row_hidden(*row, true);
            }
            if info.outline > 0 || info.xf.is_some() {
                recorder.degraded(
                    Category::Dimensions,
                    Location::Row {
                        sheet: sheet_index,
                        row: *row,
                    },
                    Reason::NotYetSupported,
                )?;
            }
        }
        if let Some(Pane::Frozen { rows, columns, .. }) = sheet.view.pane
            && (rows > 0 || columns > 0)
            && target.freeze_panes(rows, columns).is_err()
        {
            recorder.degraded(
                Category::SheetViews,
                Location::Sheet { sheet: sheet_index },
                Reason::NotYetSupported,
            )?;
        }
        let location = Location::Sheet { sheet: sheet_index };
        if let Some(color) = &sheet.tab_color {
            match argb(workbook, color) {
                Some(value) => {
                    let [blue, green, red, _] = value.to_le_bytes();
                    target.set_tab_color(Some([red, green, blue]));
                },
                None => {
                    recorder.dropped(Category::SheetViews, location, Reason::NotRepresentable)?
                },
            }
        }
        if sheet.protection.protected {
            let mut protection = litchi_xlsb::builder::SheetProtection::default();
            protection.password_hash = sheet.protection.password_hash;
            protection.objects = Some(sheet.protection.objects);
            protection.scenarios = Some(sheet.protection.scenarios);
            target.set_sheet_protection(Some(protection));
            recorder.converted(Category::Protection, 1);
        }
        for link in &sheet.hyperlinks {
            let range = link.range;
            let hyperlink = match (&link.target, &link.location) {
                (Some(url), _) => litchi_xlsb::hyperlinks::Hyperlink::new_external(
                    range.first_row,
                    range.last_row,
                    range.first_column,
                    range.last_column,
                    url.clone(),
                ),
                (None, Some(place)) => litchi_xlsb::hyperlinks::Hyperlink::new_internal(
                    range.first_row,
                    range.last_row,
                    range.first_column,
                    range.last_column,
                    place.clone(),
                ),
                (None, None) => continue,
            };
            let hyperlink = match (&link.tooltip, &link.display) {
                (Some(tooltip), Some(display)) => hyperlink
                    .with_tooltip(tooltip.clone())
                    .with_display(display.clone()),
                (Some(tooltip), None) => hyperlink.with_tooltip(tooltip.clone()),
                (None, Some(display)) => hyperlink.with_display(display.clone()),
                (None, None) => hyperlink,
            };
            if link.target.is_some() && link.location.is_some() {
                recorder.degraded(Category::Hyperlinks, location, Reason::Approximated)?;
            }
            target.add_hyperlink(hyperlink);
            recorder.converted(Category::Hyperlinks, 1);
        }
        if !sheet.validations.is_empty() {
            recorder.dropped(Category::DataValidation, location, Reason::NotYetSupported)?;
        }
        if !sheet.conditional_formats.is_empty() {
            recorder.dropped(
                Category::ConditionalFormatting,
                location,
                Reason::NotYetSupported,
            )?;
        }
        if let Some(range) = sheet.autofilter {
            target.set_auto_filter(
                range.first_row,
                range.last_row,
                range.first_column,
                range.last_column,
            );
            recorder.converted(Category::AutoFilters, 1);
        }
        if sheet.page_setup != crate::sheet::model::PageSetup::default() {
            let setup = &sheet.page_setup;
            target.set_page_setup(litchi_xlsb::PageSetup {
                paper_size: setup.paper_size.map(u32::from),
                scale: setup.scale.map(u32::from),
                fit_width: setup.fit_width.map(u32::from),
                fit_height: setup.fit_height.map(u32::from),
                landscape: setup.landscape,
                margins: setup.margins.map(|margins| litchi_xlsb::Margins {
                    left: margins[0],
                    right: margins[1],
                    top: margins[2],
                    bottom: margins[3],
                    header: margins[4],
                    footer: margins[5],
                }),
                center_horizontally: setup.center_horizontally,
                center_vertically: setup.center_vertically,
                print_gridlines: setup.print_gridlines,
                print_headings: setup.print_headings,
                fit_to_page: setup.fit_to_page,
            });
            recorder.converted(Category::PrintSettings, 1);
            if setup.header.is_some()
                || setup.footer.is_some()
                || !setup.row_breaks.is_empty()
                || !setup.column_breaks.is_empty()
            {
                recorder.degraded(Category::PrintSettings, location, Reason::NotYetSupported)?;
            }
        }
        for comment in &sheet.comments {
            target.add_comment(litchi_xlsb::comments::Record::new(
                comment.row,
                comment.column,
                comment.author.clone(),
                comment.text.clone(),
            ));
        }
        recorder.converted(Category::Comments, sheet.comments.len() as u64);
        builder.add_worksheet(target);
        styled.push(cells_styled);
    }
    if workbook.protection.structure || workbook.protection.windows {
        recorder.dropped(
            Category::Protection,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    builder.set_active_tab(workbook.active_sheet);
    let mut package = builder.build().map_err(write_error)?;
    // Cell formats. The package edit applies one cell at a time; past a
    // ceiling the formats are reported instead of applied.
    for (sheet_index, cells) in styled.iter().enumerate() {
        if cells.is_empty() {
            continue;
        }
        if cells.len() > MAX_FORMATTED_CELLS {
            recorder.degraded(
                Category::CellStyles,
                Location::Sheet { sheet: sheet_index },
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::CellFormats,
                    value: cells.len() as u64,
                    maximum: MAX_FORMATTED_CELLS as u64,
                },
            )?;
            continue;
        }
        let Some(mut edit) = package
            .edit_cell_values(sheet_index)
            .and_then(|edit| edit.resolve())
            .map_err(write_error)?
        else {
            continue;
        };
        let mut lossy_reported = false;
        let mut cache: HashMap<u32, (Format, bool)> = HashMap::new();
        for (row, column, xf) in cells {
            let (cell_format, lossy) = cache.entry(*xf).or_insert_with(|| {
                workbook
                    .styles
                    .cell_xfs
                    .get(*xf as usize)
                    .map_or((Format::default(), false), |model| format(workbook, model))
            });
            if *lossy && !lossy_reported {
                lossy_reported = true;
                recorder.degraded(
                    Category::CellStyles,
                    Location::Sheet { sheet: sheet_index },
                    Reason::Approximated,
                )?;
            }
            let reference = Reference::new(*row, *column).map_err(write_error)?;
            if edit.set_format(reference, cell_format).is_err() {
                recorder.degraded(
                    Category::CellStyles,
                    Location::Cell {
                        sheet: sheet_index,
                        row: *row,
                        column: *column,
                    },
                    Reason::NotYetSupported,
                )?;
            }
        }
        package = edit.commit().map_err(write_error)?.into_package();
    }
    // Sheet states.
    if workbook
        .sheets
        .iter()
        .any(|sheet| sheet.visibility != Visibility::Visible)
    {
        let mut edit = package.edit().map_err(write_error)?;
        for (index, sheet) in workbook.sheets.iter().enumerate() {
            let state = match sheet.visibility {
                Visibility::Visible => continue,
                Visibility::Hidden => litchi_xlsb::sheet::State::Hidden,
                Visibility::VeryHidden => litchi_xlsb::sheet::State::VeryHidden,
            };
            edit.set_sheet_state(index, state).map_err(write_error)?;
        }
        package = edit.commit().map_err(write_error)?.into_package();
    }
    if workbook.active_sheet != 0 {
        recorder.degraded(
            Category::SheetViews,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    Ok(package)
}
