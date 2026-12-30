//! Builds an XLSB package from the neutral model with the `litchi-xlsb`
//! builder, then applies cell formats and sheet states with its package
//! edits.

use litchi_core::sheet::CellValue;
use litchi_core::{FileFormat, RGBColor};
use litchi_sheet::formula::classes::Slot;
use litchi_xlsb::Package;
use litchi_xlsb::builder::{
    Builder, CellData, CellTextFormat, CellTextFormats, ColumnSpan, Worksheet,
};
use litchi_xlsb::cell_values::{BorderLine, Format, Reference};
use litchi_xlsb::package::formula::text::BuilderContext;
use litchi_xlsb::package::styles::{
    Border as XlsbBorder, BorderSide as XlsbBorderSide, BorderStyle as XlsbBorderStyle,
};
use litchi_xlsb::package::styles_table::{Fill as XlsbFill, Font as XlsbFont};
use litchi_xlsb::package::{PhoneticString, SharedStringRun};
use litchi_xlsb::styles::{self, CellFormat};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::text;
use crate::sheet::model::{
    Color, Font, FormulaKind, Line, LineStyle, NameScope, Pane, Pattern, RichText, SheetStorage,
    Underline, Value, Visibility, Workbook, Xf,
};

/// Formula text the XLSB compiler accepts: whole rows and columns become
/// explicit areas.
pub(in crate::sheet) fn xlsb_text(expr: &crate::sheet::formula::Expr) -> String {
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

fn xlsb_font(workbook: &Workbook, font: &Font) -> XlsbFont {
    XlsbFont {
        name: font.name.clone(),
        size: f64::from(font.height) / 20.0,
        color: argb(workbook, &font.color),
        bold: font.bold,
        italic: font.italic,
        underline: font.underline != Underline::None,
        strike: font.strike,
    }
}

fn approximate_font(font: &Font) -> bool {
    font.outline
        || font.shadow
        || font.script != crate::sheet::model::Script::Baseline
        || !matches!(font.underline, Underline::None | Underline::Single)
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
    let mut lossy = approximate_font(&font)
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
        let font = workbook.styles.fonts.get(xf.font as usize).map_or_else(
            || xlsb_font(workbook, &Font::default()),
            |font| xlsb_font(workbook, font),
        );
        let font_id = builder.styles_mut().intern_font(font) as u32;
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

/// Run and pronunciation fonts can be absent from the cell format table.
fn run_font(
    workbook: &Workbook,
    objects: &litchi_xlsx::authoring::ObjectParts,
    builder: &mut Builder,
    fonts: &mut HashMap<u32, (u16, bool)>,
    index: u32,
) -> std::result::Result<(u16, bool), Reason> {
    if let Some(&value) = fonts.get(&index) {
        return Ok(value);
    }
    let font = workbook
        .styles
        .fonts
        .get(index as usize)
        .ok_or(Reason::UnreadableSource)?;
    if !(1..=31).contains(&font.name.encode_utf16().count())
        || !(20..=8191).contains(&font.height)
        || font.family > 5
    {
        return Err(Reason::NotYetSupported);
    }
    let encoded = xlsb_font(workbook, font);
    let approximate = !matches!(font.underline, Underline::None | Underline::Single)
        || (!matches!(font.color, Color::Auto | Color::Indexed(64)) && encoded.color.is_none());
    let details = styles::FontDetails {
        effects: (u16::from(font.outline) << 4) | (u16::from(font.shadow) << 5),
        script: match font.script {
            crate::sheet::model::Script::Baseline => 0,
            crate::sheet::model::Script::Superscript => 1,
            crate::sheet::model::Script::Subscript => 2,
        },
        family: font.family,
        charset: font.charset,
        scheme: match objects.font_scheme(index) {
            litchi_xlsx::style::cell_format::Scheme::None => 0,
            litchi_xlsx::style::cell_format::Scheme::Major => 1,
            litchi_xlsx::style::cell_format::Scheme::Minor => 2,
        },
    };
    let id = builder
        .styles_mut()
        .intern_font_with_details(encoded, details);
    let result = (
        u16::try_from(id).map_err(|_| Reason::NotYetSupported)?,
        approximate,
    );
    fonts.insert(index, result);
    Ok(result)
}

/// Register each source font once. Validate UTF-16 boundaries before handing
/// runs to the builder so a malformed style cannot discard the cell text.
fn text_runs(
    workbook: &Workbook,
    objects: &litchi_xlsx::authoring::ObjectParts,
    builder: &mut Builder,
    fonts: &mut HashMap<u32, (u16, bool)>,
    string: &RichText,
) -> std::result::Result<(Arc<[SharedStringRun]>, bool), Reason> {
    if string.runs.len() > 0x7fff || string.text.encode_utf16().count() > 0x7fff {
        return Err(Reason::NotYetSupported);
    }
    let mut chars = string.text.chars();
    let mut offset = 0;
    let mut approximate = false;
    let mut runs = Vec::with_capacity(string.runs.len());
    for run in &string.runs {
        if !runs.is_empty() && run.start <= offset {
            return Err(Reason::UnreadableSource);
        }
        while offset < run.start {
            offset += chars.next().ok_or(Reason::UnreadableSource)?.len_utf16() as u32;
        }
        if offset != run.start || chars.as_str().is_empty() {
            return Err(Reason::UnreadableSource);
        }
        let (font_id, lossy) = run_font(workbook, objects, builder, fonts, run.font)?;
        approximate |= lossy;
        runs.push(SharedStringRun {
            character_index: u16::try_from(offset).map_err(|_| Reason::UnreadableSource)?,
            font_id,
        });
    }
    Ok((runs.into(), approximate))
}

fn pronunciation(
    base: &str,
    guide: &crate::sheet::model::Phonetic,
    kind: litchi_xlsx::PhoneticType,
    alignment: litchi_xlsx::PhoneticAlignment,
) -> std::result::Result<PhoneticString, Reason> {
    use litchi_xlsb::package::{PhoneticAlignment, PhoneticRun, PhoneticType};

    let length = guide.text.encode_utf16().count();
    if length > 0x7fff || guide.runs.len() > 0x7fff || base.encode_utf16().count() > 0x7fff {
        return Err(Reason::NotYetSupported);
    }
    let mut offset = 0;
    let mut runs = Vec::with_capacity(guide.runs.len());
    for &(first, last, start, end) in &guide.runs {
        if start != offset || end <= start || first >= last {
            return Err(Reason::UnreadableSource);
        }
        runs.push(PhoneticRun {
            phonetic_character_index: u16::try_from(start).map_err(|_| Reason::UnreadableSource)?,
            base_character_index: u16::try_from(first).map_err(|_| Reason::UnreadableSource)?,
            base_character_count: u16::try_from(last - first)
                .map_err(|_| Reason::UnreadableSource)?,
        });
        offset = end;
    }
    if offset as usize != length {
        return Err(Reason::UnreadableSource);
    }
    let result = PhoneticString {
        text: guide.text.clone(),
        runs,
        font_id: 0,
        phonetic_type: match kind {
            litchi_xlsx::PhoneticType::HalfWidthKatakana => PhoneticType::HalfWidthKatakana,
            litchi_xlsx::PhoneticType::FullWidthKatakana => PhoneticType::FullWidthKatakana,
            litchi_xlsx::PhoneticType::Hiragana => PhoneticType::Hiragana,
            litchi_xlsx::PhoneticType::NoConversion => PhoneticType::NoConversion,
        },
        alignment: match alignment {
            litchi_xlsx::PhoneticAlignment::Left => PhoneticAlignment::Left,
            litchi_xlsx::PhoneticAlignment::Center => PhoneticAlignment::Center,
            litchi_xlsx::PhoneticAlignment::Distributed => PhoneticAlignment::Distributed,
            litchi_xlsx::PhoneticAlignment::NoControl => PhoneticAlignment::NoControl,
        },
    };
    result
        .validate_ranges(base)
        .map_err(|_| Reason::UnreadableSource)?;
    Ok(result)
}

/// The two layers are independent. A malformed reading should not flatten
/// the base formatting, or an invalid font change discard the guide.
fn text_format(
    workbook: &Workbook,
    objects: &litchi_xlsx::authoring::ObjectParts,
    builder: &mut Builder,
    fonts: &mut HashMap<u32, (u16, bool)>,
    index: u32,
) -> (CellTextFormat, Option<Reason>) {
    let string = &workbook.strings[index as usize];
    let mut format = CellTextFormat::default();
    let mut loss = None;
    if !string.runs.is_empty() {
        match text_runs(workbook, objects, builder, fonts, string) {
            Ok((runs, approximate)) => {
                format.runs = runs;
                if approximate {
                    loss = Some(Reason::Approximated);
                }
            },
            Err(reason) => loss = Some(reason),
        }
    }
    if let Some(guide) = &string.phonetic {
        let (kind, alignment) = objects.phonetic_format(index);
        let reading = pronunciation(&string.text, guide, kind, alignment).and_then(|mut result| {
            let (id, approximate) = run_font(workbook, objects, builder, fonts, guide.font)?;
            result.font_id = id;
            if approximate && loss.is_none() {
                loss = Some(Reason::Approximated);
            }
            Ok(result)
        });
        match reading {
            Ok(item) => format.phonetic = Some(Arc::new(item)),
            Err(reason) => loss = Some(reason),
        }
    }
    (format, loss)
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

/// Read the actual name ordinals chosen by the native token compiler. This
/// includes operands inside calls and grouped formulas.
pub(super) fn compile_names(
    context: &BuilderContext,
    text: &str,
    sheet: u32,
    origin: Option<(u32, u32)>,
    root: Slot,
) -> Option<(litchi_xlsb::formula::ParsedFormula, Vec<usize>)> {
    let parsed = context.compile_in(text, sheet, origin, root).ok()?;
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
    storage: &[SheetStorage],
    indexed_operands: &[(usize, String)],
    objects: &litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<Package> {
    write_workbook(
        workbook,
        storage,
        indexed_operands,
        objects,
        false,
        recorder,
    )
}

pub(crate) fn write_xlsx(
    workbook: &Workbook,
    storage: &[SheetStorage],
    objects: &litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<Package> {
    write_workbook(workbook, storage, &[], objects, true, recorder)
}

fn write_workbook(
    workbook: &Workbook,
    storage: &[SheetStorage],
    indexed_operands: &[(usize, String)],
    objects: &litchi_xlsx::authoring::ObjectParts,
    from_xlsx: bool,
    recorder: &mut Recorder<'_>,
) -> Result<Package> {
    let names: Vec<String> = workbook
        .sheets
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect();
    let mut context = BuilderContext::new(names);
    let mut builder = Builder::new();
    use litchi_xlsx::calculation_properties::Mode;
    builder
        .calc_mut()
        .set_mode(match objects.calculation_mode() {
            Mode::Manual => litchi_xlsb::calc::Mode::Manual,
            Mode::Automatic => litchi_xlsb::calc::Mode::Auto,
            Mode::AutomaticExceptTables => litchi_xlsb::calc::Mode::AutoNoTables,
        });
    if objects.full_calculation_on_load() {
        builder
            .calc_mut()
            .set_opt(litchi_xlsb::calc::Opts::FULL_ON_LOAD, true)
            .map_err(|error| write_error(error.into()))?;
    }
    let style_indexes = register_styles(workbook, &mut builder, recorder)?;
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
                    Slot::root(true, true),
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
    let mut styled = Vec::new();
    let mut string_runs = CellTextFormats::new();
    let mut run_fonts = HashMap::new();
    let mut newest_run = None;
    let mut encoded_runs = HashMap::new();
    let mut streams = Vec::new();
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
        let mut rich_cells = Vec::new();
        let mut rich_count = 0u64;
        let mut style_count = 0u64;
        let mut cell_count = 0u64;
        let mut arrays = Vec::new();
        // Array groups replace existing caches over their entire rectangle.
        // Only those sheets require the random-access builder.
        let stream = !sheet.cells.iter().any(|c| {
            c.formula
                .as_ref()
                .is_some_and(|f| matches!(f.kind, FormulaKind::Array(_)))
        });
        let mut formulas = Vec::new();
        let mut bounds = None;
        let current = u32::try_from(sheet_index).unwrap_or(0);
        let extra = storage.get(sheet_index);
        let mut rendered = extra
            .into_iter()
            .flat_map(|data| &data.binary_formulas)
            .peekable();
        for (i, (cell, last)) in crate::sheet::model::spans(&sheet.cells, extra).enumerate() {
            let count = u64::from(last - cell.column) + 1;
            cell_count += count;
            if cell.xf != 0 {
                style_count += count;
                if style_count <= MAX_FORMATTED_CELLS as u64 {
                    cells_styled.extend((cell.column..=last).map(|col| (cell.row, col, cell.xf)));
                }
            } else if cell.formula.is_none()
                && cell.value == Value::Blank
                && rendered.peek().is_none_or(|(index, _)| *index != i)
            {
                continue;
            }
            let location = Location::Cell {
                sheet: sheet_index,
                row: cell.row,
                column: cell.column,
            };
            let mut binary = None;
            let body;
            let formula = if let Some((_, text)) = rendered.next_if(|(index, _)| *index == i) {
                Some((&FormulaKind::Normal, text.as_str()))
            } else if let Some(formula) = &cell.formula {
                body = xlsb_text(&formula.expr);
                Some((&formula.kind, body.as_str()))
            } else {
                None
            };
            if let Some((kind, text)) = formula {
                let compiled = compile_names(
                    &context,
                    text,
                    current,
                    None,
                    Slot::root(false, matches!(kind, FormulaKind::Array(_))),
                )
                .filter(|(_, refs)| !refs.iter().any(|i| unavailable.contains(i)));
                if let Some((parsed, _)) = compiled {
                    match kind {
                        FormulaKind::Normal => {
                            binary = Some(parsed);
                            recorder.converted(Category::Formulas, 1);
                        },
                        FormulaKind::Array(range) => arrays.push((*range, parsed, location)),
                    }
                } else {
                    crate::sheet::names::lost_formula(recorder, location, &cell.value)?;
                }
            } else if let Value::Text(index) = cell.value
                && workbook
                    .strings
                    .get(index as usize)
                    .is_some_and(|text| !text.runs.is_empty() || text.phonetic.is_some())
            {
                rich_count += count;
                if rich_count <= MAX_FORMATTED_CELLS as u64 {
                    rich_cells.push((cell.row, cell.column, last, index));
                } else {
                    recorder.degraded(
                        Category::CharacterFormatting,
                        location,
                        Reason::ExceedsTargetLimit {
                            limit: crate::report::TargetLimit::CellFormats,
                            value: rich_count,
                            maximum: MAX_FORMATTED_CELLS as u64,
                        },
                    )?;
                }
            }
            if stream {
                let (_, max_col) = bounds.get_or_insert((0, 0u32));
                bounds = Some((cell.row, (*max_col).max(last)));
                if let Some(parsed) = binary {
                    formulas.push(((cell.row, cell.column), parsed));
                }
            } else if let Some(parsed) = binary {
                target.set_cell_formula_binary(
                    cell.row,
                    cell.column,
                    cell_value(workbook, &cell.value),
                    parsed,
                    cell.value == Value::Blank,
                    0,
                );
            } else {
                for column in cell.column..=last {
                    target.set_cell(cell.row, column, cell_value(workbook, &cell.value));
                }
            }
        }
        streams.push(bounds.map(|(row, column)| (row, column, formulas)));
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
                            unused_flags: 0,
                        })
                        .is_ok()
                });
            if installed {
                recorder.converted(Category::Formulas, 1);
            } else {
                recorder.degraded(Category::Formulas, location, Reason::FormulaNotTranslatable)?;
            }
        }
        // Installed array groups can replace a string cell with a formula
        // cache. Only scalar string cells participate in the shared table.
        for (row, column, last, index) in rich_cells {
            let location = Location::Cell {
                sheet: sheet_index,
                row,
                column,
            };
            // New strings normally arrive in index order. Keep the newest
            // format for adjacent repeats, and grow the map only for older
            // indices that occur again or arrive out of order.
            let mut encode = || text_format(workbook, objects, &mut builder, &mut run_fonts, index);
            if newest_run.as_ref().is_none_or(|(id, _)| index > *id) {
                newest_run = Some((index, encode()));
            }
            let (format, loss) = match &newest_run {
                Some((id, cached)) if index == *id => cached,
                _ => encoded_runs.entry(index).or_insert_with(encode),
            };
            if let Some(reason) = loss {
                recorder.degraded(Category::CharacterFormatting, location, reason.clone())?;
            }
            if format.runs.is_empty() && format.phonetic.is_none() {
                continue;
            }
            for col in column..=last {
                if stream || matches!(target.get_cell(row, col), Some(CellValue::String(_))) {
                    let mut value = format.clone();
                    value.show_phonetic =
                        value.phonetic.is_some() && objects.shows_phonetic(sheet_index, row, col);
                    string_runs.insert((sheet_index, row, col), value);
                    recorder.converted(Category::CharacterFormatting, 1);
                } else {
                    recorder.degraded(
                        Category::CharacterFormatting,
                        Location::Cell {
                            sheet: sheet_index,
                            row,
                            column: col,
                        },
                        Reason::NotYetSupported,
                    )?;
                }
            }
        }
        recorder.converted(Category::Cells, cell_count);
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
        let location = Location::Sheet { sheet: sheet_index };
        match sheet.view.pane {
            Some(Pane::Frozen {
                rows,
                columns,
                top_row,
                left_column,
            }) if rows > 0 || columns > 0 => {
                // SpreadsheetML can scroll independently of the freeze
                // boundary. Keep the old anchor for a missing or inconsistent
                // origin, but account for a position we cannot represent.
                if from_xlsx && (top_row, left_column) != (rows, columns) {
                    let applied = litchi_sheet::Cell::at(top_row, left_column)
                        .is_ok_and(|cell| target.freeze_panes_at(rows, columns, cell).is_ok());
                    if !applied {
                        let _ = target.freeze_panes(rows, columns);
                        recorder.degraded(
                            Category::SheetViews,
                            location,
                            Reason::NotRepresentable,
                        )?;
                    }
                } else if target.freeze_panes(rows, columns).is_err() {
                    recorder.degraded(Category::SheetViews, location, Reason::NotYetSupported)?;
                }
            },
            Some(_) if from_xlsx => {
                recorder.dropped(Category::SheetViews, location, Reason::NotYetSupported)?;
            },
            _ => {},
        }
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
                (None, None) => {
                    recorder.dropped(Category::Hyperlinks, location, Reason::UnreadableSource)?;
                    continue;
                },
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
            storage.get(sheet_index),
            &context,
            &unavailable,
            (&mut target, builder.styles_mut()),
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
        let first_page = objects.first_page_number(sheet_index);
        if sheet.page_setup != crate::sheet::model::PageSetup::default() || first_page.is_some() {
            let setup = &sheet.page_setup;
            target.set_first_page_number(first_page);
            let mut page_setup = litchi_xlsb::PageSetup::default();
            page_setup.paper_size = setup.paper_size.map(u32::from);
            page_setup.scale = setup.scale.map(u32::from);
            page_setup.fit_width = setup.fit_width.map(u32::from);
            page_setup.fit_height = setup.fit_height.map(u32::from);
            page_setup.landscape = setup.landscape;
            page_setup.margins = setup.margins.map(|margins| litchi_xlsb::Margins {
                left: margins[0],
                right: margins[1],
                top: margins[2],
                bottom: margins[3],
                header: margins[4],
                footer: margins[5],
            });
            page_setup.center_horizontally = setup.center_horizontally;
            page_setup.center_vertically = setup.center_vertically;
            page_setup.print_gridlines = setup.print_gridlines;
            page_setup.print_headings = setup.print_headings;
            page_setup.fit_to_page = setup.fit_to_page;
            target.set_page_setup(page_setup);
            recorder.converted(Category::PrintSettings, 1);
            // Calc imports the XLSB landscape flag but can keep the portrait
            // paper dimensions. Never set BrtPageSetup's reserved bit to
            // force a size swap ([MS-XLSB] 2.4.722).
            if from_xlsx && setup.landscape == Some(true) {
                recorder.degraded(Category::PrintSettings, location, Reason::Approximated)?;
            }
            let mut missing_text = setup.header.is_some() || setup.footer.is_some();
            if missing_text
                && target
                    .set_header_footer(setup.header.as_deref(), setup.footer.as_deref())
                    .is_ok()
            {
                recorder.converted(Category::HeadersFooters, 1);
                missing_text = false;
            }
            if missing_text || !setup.row_breaks.is_empty() || !setup.column_breaks.is_empty() {
                recorder.degraded(Category::PrintSettings, location, Reason::NotYetSupported)?;
            }
        }
        for comment in &sheet.comments {
            let mut note = litchi_xlsb::comments::Record::new(
                comment.row,
                comment.column,
                comment.author.clone(),
                comment.text.clone(),
            );
            note.set_visible(comment.visible);
            target.add_comment(note);
        }
        if let Some(boxes) = objects.note_boxes(sheet_index) {
            target.set_note_boxes(boxes.clone());
        }
        recorder.converted(Category::Comments, sheet.comments.len() as u64);
        builder.add_worksheet(target);
        if style_count > MAX_FORMATTED_CELLS as u64 {
            cells_styled = Vec::new();
        }
        styled.push((style_count, cells_styled));
    }
    if workbook.protection.structure || workbook.protection.windows {
        recorder.dropped(
            Category::Protection,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    drop(newest_run);
    drop(encoded_runs);
    drop(run_fonts);
    builder
        .set_first_tab(workbook.first_visible_sheet)
        .set_active_tab(workbook.active_sheet);
    let mut package = builder
        .build_with_cell_text(
            |index| {
                let (row, column, formulas) = streams[index].take()?;
                let mut formulas = formulas.into_iter().peekable();
                let cells =
                    crate::sheet::model::spans(&workbook.sheets[index].cells, storage.get(index))
                        // Only ordinary blanks form runs. A single blank can
                        // also be an uncached formula compiled from source text.
                        .filter(|(cell, last)| cell.xf != 0 || cell.column == *last)
                        .flat_map(|(cell, last)| {
                            (cell.column..=last).map(move |column| (cell, column))
                        })
                        .filter_map(move |(cell, col)| {
                            let parsed = formulas.next_if(|(at, _)| *at == (cell.row, col));
                            if parsed.is_none()
                                && cell.xf == 0
                                && cell.formula.is_none()
                                && cell.value == Value::Blank
                            {
                                return None;
                            }
                            let plain = cell_value(workbook, &cell.value);
                            let data = if let Some((_, parsed)) = parsed {
                                CellData {
                                    value: CellValue::Formula {
                                        formula: String::new(),
                                        cached_value: Some(Box::new(plain)),
                                        is_array: false,
                                        array_range: None,
                                    },
                                    style: 0,
                                    formula_binary: Some(parsed),
                                    formula_flags: if cell.value == Value::Blank { 2 } else { 0 },
                                }
                            } else {
                                CellData {
                                    value: plain,
                                    style: 0,
                                    formula_binary: None,
                                    formula_flags: 0,
                                }
                            };
                            Some((cell.row, col, data))
                        });
                Some((row, column, cells))
            },
            string_runs,
        )
        .map_err(write_error)?;
    // Cell formats. The package edit applies one cell at a time; past a
    // ceiling the formats are reported instead of applied.
    for (sheet_index, (count, cells)) in styled.iter().enumerate() {
        if *count == 0 {
            continue;
        }
        if *count > MAX_FORMATTED_CELLS as u64 {
            recorder.degraded(
                Category::CellStyles,
                Location::Sheet { sheet: sheet_index },
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::CellFormats,
                    value: *count,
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
