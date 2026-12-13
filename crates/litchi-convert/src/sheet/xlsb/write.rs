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
pub(super) fn xlsb_text(expr: &crate::sheet::formula::Expr) -> String {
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
        || border.diagonal.style != LineStyle::None;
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
    source: FileFormat,
    builder: &mut Builder,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u32>> {
    if source == FileFormat::Ods
        && let Some(xf) = workbook.styles.cell_xfs.first()
    {
        builder.styles_mut().set_normal_protection(true, false);
        builder
            .styles_mut()
            .set_cell_xf_protection(0, xf.locked, xf.hidden)
            .map_err(write_error)?;
    }
    let mut references = BTreeMap::new();
    for (sheet, value) in workbook.sheets.iter().enumerate() {
        // ODF repeats can cover entire columns. Emit their shared formats
        // alongside the values in the initial stream.
        if source == FileFormat::Ods {
            for cell in &value.cells {
                if cell.xf != 0 {
                    references.entry(cell.xf).or_insert(Location::Cell {
                        sheet,
                        row: cell.row,
                        column: cell.column,
                    });
                }
            }
        }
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
            } else if source == FileFormat::Ods {
                let id = workbook
                    .styles
                    .number_format_code(xf.number_format)
                    .and_then(|code| builder.styles_mut().intern_number_format(&code).ok());
                match id {
                    Some(id) => u32::from(id),
                    None => {
                        recorder.degraded(
                            Category::NumberFormats,
                            location,
                            Reason::NotRepresentable,
                        )?;
                        0
                    },
                }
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
        if lossy || xf.quote_prefix || (source != FileFormat::Ods && (!xf.locked || xf.hidden)) {
            recorder.degraded(Category::CellStyles, location, Reason::Approximated)?;
        }
        let id = builder.styles_mut().add_cell_xf(cell);
        if source == FileFormat::Ods {
            builder
                .styles_mut()
                .set_cell_xf_protection(id, xf.locked, xf.hidden)
                .map_err(write_error)?;
        }
        indexes[xf_index as usize] = id as u32;
    }
    if source == FileFormat::Ods && workbook.styles.cell_styles.len() > 1 {
        // A named numeric parent can be preserved directly when its
        // effective child has exactly the same properties.
        let mut parents = BTreeMap::new();
        for (xf, &id) in workbook.styles.cell_xfs.iter().zip(&indexes) {
            if let Some(parent) = xf.parent
                && parent != 0
                && id != 0
            {
                let mut detached = xf.clone();
                detached.parent = None;
                if workbook.styles.style_xfs.get(parent as usize) == Some(&detached) {
                    parents.insert(parent, id);
                } else {
                    recorder.degraded(
                        Category::CellStyles,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?;
                }
            }
        }
        for style in workbook
            .styles
            .cell_styles
            .iter()
            .filter(|s| s.builtin.is_none())
        {
            if !parents.get(&style.xf).is_some_and(|&id| {
                builder
                    .styles_mut()
                    .name_cell_xf(id as usize, &style.name)
                    .is_ok()
            }) {
                recorder.dropped(
                    Category::CellStyles,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            }
        }
    }
    Ok(indexes)
}

fn cell_value(workbook: &Workbook, value: &Value, normalize_zero: bool) -> CellValue {
    match value {
        Value::Blank => CellValue::Empty,
        // BIFF12 rejects a negative-zero Xnum, including in formula caches.
        Value::Number(number) => CellValue::Float(if normalize_zero && *number == 0.0 {
            0.0
        } else {
            *number
        }),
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

/// Read the actual name ordinals chosen by the native token compiler. This
/// includes operands inside calls and grouped formulas.
pub(super) fn compile_names(
    context: &BuilderContext,
    text: &str,
    sheet: u32,
    origin: Option<(u32, u32)>,
) -> Option<(litchi_xlsb::formula::ParsedFormula, Vec<usize>)> {
    let parsed = context.compile_at(text, sheet, origin).ok()?;
    let refs = if context.name_bindings().entries().is_empty() {
        Vec::new()
    } else {
        litchi_xlsb::formula::Parser::with_base_cell_and_extra(
            &parsed.rgce,
            &parsed.rgcb,
            origin.unwrap_or_default().0,
            origin.unwrap_or_default().1,
            litchi_xlsb::raw::Limits::DEFAULT,
        )
        .parse()
        .ok()?
        .iter()
        .filter_map(litchi_xlsb::formula::Token::name_ordinal)
        .collect()
    };
    Some((parsed, refs))
}

/// Writes `workbook` as an XLSB package.
pub(crate) fn write(
    workbook: &Workbook,
    source: FileFormat,
    indexed_operands: &[(usize, String)],
    recorder: &mut Recorder<'_>,
) -> Result<Package> {
    // Keep native strict writes subject to the leaf writer's Xnum check.
    let normalize_zero =
        source == FileFormat::Ods || recorder.options().on_loss != crate::OnLoss::Fail;
    let names: Vec<String> = workbook
        .sheets
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect();
    let mut context = BuilderContext::new(names);
    let mut builder = Builder::new();
    let style_indexes = register_styles(workbook, source, &mut builder, recorder)?;
    builder.set_date_system(workbook.date1904);
    // Names first: the builder's name table order is the compile context.
    for (index, name) in workbook.names.iter().enumerate() {
        let binding = name.binding(index);
        context.add_name_binding(binding);
    }
    for (ordinal, operand) in indexed_operands {
        // The projection reserved this spelling against every declaration.
        let inserted = context.bind_indexed_operand(operand, *ordinal);
        debug_assert!(inserted);
    }
    let table = context.name_bindings();
    let mut tokens = Vec::with_capacity(workbook.names.len());
    let mut dependencies = Vec::with_capacity(workbook.names.len());
    let mut unavailable = HashSet::new();
    for (index, name) in workbook.names.iter().enumerate() {
        let parsed = name
            .formula
            .as_ref()
            .and_then(|f| {
                compile_names(
                    &context,
                    &xlsb_text(f),
                    name.scope.formula_sheet() as u32,
                    None,
                )
            })
            .filter(|(p, _)| p.rgcb.is_empty());
        if parsed.is_none() {
            unavailable.insert(index);
        }
        let (body, refs) =
            parsed.map_or_else(|| (None, Vec::new()), |(p, refs)| (Some(p.rgce), refs));
        tokens.push(body);
        dependencies.push(refs);
    }
    let unavailable = table.unavailable_xlsb_operands(&dependencies, unavailable);
    for (binding, body) in table.entries().iter().zip(tokens) {
        let index = binding.ordinal;
        let name = &workbook.names[index];
        let usable = body.filter(|_| !dependencies[index].iter().any(|i| unavailable.contains(i)));
        let tokens = if let Some(tokens) = usable {
            tokens
        } else {
            recorder.dropped(
                Category::DefinedNames,
                Location::DefinedName { index },
                Reason::FormulaNotTranslatable,
            )?;
            vec![0x1c, 0x17]
        };
        let scope = match binding.scope {
            NameScope::Workbook => None,
            NameScope::Sheet(i) => Some(i as u32),
        };
        let definition =
            litchi_xlsb::named_ranges::Definition::new(binding.spelling.clone(), scope)
                .with_formula(tokens)
                .with_hidden(name.hidden);
        let mut comment = name.comment.as_deref();
        if let Some(s) = comment
            && s.encode_utf16().count() > 255
        {
            recorder.degraded(
                Category::DefinedNames,
                Location::DefinedName { index },
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::TextLength,
                    value: s.encode_utf16().count() as u64,
                    maximum: 255,
                },
            )?;
            comment = None;
        }
        builder.add_name_with_comment(
            definition,
            binding.builtin.is_some(),
            comment.map(str::to_owned),
        );
    }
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
        let mut arrays = Vec::new();
        let current = u32::try_from(sheet_index).unwrap_or(0);
        for cell in &sheet.cells {
            let location = Location::Cell {
                sheet: sheet_index,
                row: cell.row,
                column: cell.column,
            };
            // Calc can expand repeated styles beyond the post-write edit ceiling.
            let index = if source == FileFormat::Ods {
                style_indexes.get(cell.xf as usize).copied().unwrap_or(0)
            } else {
                0
            };
            let plain = cell_value(workbook, &cell.value, normalize_zero);
            if let Some(formula) = &cell.formula {
                let text = xlsb_text(&formula.expr);
                let compiled = compile_names(&context, &text, current, None)
                    .filter(|(_, refs)| !refs.iter().any(|i| unavailable.contains(i)));
                if let Some((parsed, _)) = compiled {
                    match &formula.kind {
                        FormulaKind::Normal => {
                            target.set_cell_formula_binary(
                                cell.row,
                                cell.column,
                                plain,
                                parsed,
                                matches!(cell.value, Value::Blank),
                                index,
                            );
                            recorder.converted(Category::Formulas, 1);
                        },
                        FormulaKind::Array(range) => {
                            // Install groups after their members have been written so every
                            // original cache is available when the builder makes the group.
                            target.set_cell_with_style(cell.row, cell.column, plain, index);
                            arrays.push((*range, parsed, location));
                        },
                    }
                } else {
                    crate::sheet::names::lost_formula(recorder, location, &cell.value)?;
                    target.set_cell_with_style(cell.row, cell.column, plain, index);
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
                target.set_cell_with_style(cell.row, cell.column, plain, index);
            } else if cell.xf != 0 {
                target.set_cell_with_style(cell.row, cell.column, CellValue::Empty, index);
            }
            if cell.xf != 0 && index == 0 {
                cells_styled.push((cell.row, cell.column, cell.xf));
            }
        }
        for (range, formula, location) in arrays {
            use litchi_xlsb::formula::{Group, GroupKind, Range};
            let binary_range = Range::new(
                range.first_row,
                range.last_row,
                range.first_column,
                range.last_column,
            );
            let installed = binary_range
                .ok()
                .filter(|v| {
                    (u64::from(v.row_last - v.row_first) + 1)
                        * (u64::from(v.col_last - v.col_first) + 1)
                        <= recorder.options().limits.max_output_bytes / 8
                })
                .is_some_and(|range| {
                    target
                        .set_formula_group_binary(Group {
                            kind: GroupKind::Array,
                            range,
                            formula,
                            always_calculate: false,
                        })
                        .is_ok()
                });
            if installed {
                recorder.converted(Category::Formulas, 1);
            } else {
                recorder.degraded(Category::Formulas, location, Reason::FormulaNotTranslatable)?;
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
            if column.first <= 16_383
                && (column.width.is_some()
                    || column.hidden
                    || source == FileFormat::Ods
                        && column.xf.is_some_and(|id| {
                            workbook
                                .styles
                                .cell_xfs
                                .get(id as usize)
                                .is_some_and(|xf| !xf.locked || xf.hidden)
                        }))
            {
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
        // The Excel importers supply cached row metrics. Preserve their
        // original behavior: only rows with serialized cells carry them.
        // Calc also has explicit runs of empty, hidden or sized rows.
        let mut written = sheet
            .cells
            .iter()
            .filter(|cell| cell.formula.is_some() || cell.xf != 0 || cell.value != Value::Blank)
            .peekable();
        for (row, info) in &sheet.rows {
            if source != FileFormat::Ods && (info.height.is_some() || info.hidden) {
                while written.next_if(|cell| cell.row < *row).is_some() {}
            }
            if source == FileFormat::Ods || written.peek().is_some_and(|cell| cell.row == *row) {
                if let Some(height) = info.height {
                    target.set_row_height(*row, f64::from(height) / 20.0);
                }
                if info.hidden {
                    target.set_row_hidden(*row, true);
                }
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
        super::rules::write(
            sheet,
            sheet_index,
            &context,
            &unavailable,
            &mut target,
            recorder,
        )?;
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
    // Array anchors and formats supplied by native readers use package edits. Bound
    // these individually materialised changes after the direct writes.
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
                workbook.styles.cell_xfs.get(*xf as usize).map_or(
                    (Format::default(), false),
                    |model| {
                        let (format, lossy) = format(workbook, model);
                        (format, lossy || !model.locked || model.hidden)
                    },
                )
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

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_core::sheet::{Cell as _, Worksheet as _};

    #[test]
    fn binary_numbers_and_formula_caches_keep_native_strict_zero_sign() {
        let book = Workbook::default();
        for number in [-0.0, 0.0, -1.5] {
            let CellValue::Float(actual) = cell_value(&book, &Value::Number(number), true) else {
                panic!("expected a floating point value")
            };
            let CellValue::Float(strict) = cell_value(&book, &Value::Number(number), false) else {
                panic!("expected a floating point value")
            };
            assert_eq!(strict.to_bits(), number.to_bits());
            assert_eq!(
                actual.to_bits(),
                if number == 0.0 { 0 } else { number.to_bits() }
            );
        }
    }

    #[test]
    fn calc_cell_protection_is_written_for_each_format() {
        use crate::sheet::model::{Cell, Sheet};
        let opts = crate::Options::new();
        {
            let source = FileFormat::Ods;
            let mut model = Workbook::default();
            let mut sheet = Sheet::new("Grid");
            sheet.protection.protected = true;
            for (i, (locked, hidden)) in
                [(true, false), (false, false), (true, true), (false, true)]
                    .into_iter()
                    .enumerate()
            {
                model.styles.cell_xfs.push(Xf {
                    locked,
                    hidden,
                    ..Xf::default()
                });
                let xf = u32::try_from(model.styles.cell_xfs.len() - 1).unwrap();
                sheet.cells.push(Cell {
                    row: 0,
                    column: u32::try_from(i).unwrap(),
                    xf,
                    value: Value::Number(1.),
                    formula: None,
                });
            }
            model.sheets.push(sheet);
            let binary = write(&model, source, &[], &mut Recorder::new(&opts)).unwrap();
            let book = binary.workbook().unwrap();
            let grid = book.grid(0).unwrap().unwrap();
            let flags = grid
                .worksheet()
                .cells()
                .map(|cell| {
                    let xf = book
                        .style_details()
                        .format(cell.unwrap().style_id() as usize)
                        .unwrap();
                    (xf.locked, xf.hidden)
                })
                .collect::<Vec<_>>();
            assert_eq!(
                flags,
                [(true, false), (false, false), (true, true), (false, true)]
            );
        }
    }

    #[test]
    fn xlsx_input_cells_stay_editable_on_the_protected_print_sheet() {
        let input = include_bytes!(
            "../../../../../test-data/microsoft-office/excel/excel-interaction-print.xlsx"
        );
        let data = crate::convert(input, FileFormat::Xlsb, &crate::Options::new())
            .unwrap()
            .output;
        let binary = Package::from_bytes(&data).unwrap();
        let book = binary.workbook().unwrap();
        let grid = book.grid(0).unwrap().unwrap();
        let b2 = grid
            .worksheet()
            .cells()
            .map(|cell| cell.unwrap())
            .find(|cell| cell.row() == 2 && cell.column() == 2)
            .unwrap();
        assert!(
            !book
                .style_details()
                .format(b2.style_id() as usize)
                .unwrap()
                .locked
        );
    }
}
