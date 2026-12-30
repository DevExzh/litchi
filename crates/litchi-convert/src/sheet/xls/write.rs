//! XLS serialization through the typed leaf-crate authoring surface.

use litchi_core::FileFormat;
use litchi_xls::writer::book as leaf;

use crate::convert::write_limited;
use crate::error::{Error, LeafError, Result};
use crate::report::{Category, Location, Reason, Recorder, TargetLimit};
use crate::sheet::model;

/// Writes the neutral workbook through `litchi-xls`'s typed BIFF8 authoring
/// model. BIFF records and the compound-file container remain owned by the
/// leaf crate.
pub(crate) fn write(
    workbook: model::Workbook,
    indexed_operands: &[(usize, String)],
    external_links: &[Option<leaf::ExternalLink>],
    objects: &litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let mut shown = Vec::new();
    for (index, sheet) in workbook.sheets.iter().enumerate() {
        for (note, comment) in sheet.comments.iter().enumerate() {
            if comment.visible {
                shown.push((index, note));
            }
        }
    }
    let book = translate_book(workbook, objects, recorder)?;
    use litchi_xlsx::calculation_properties::Mode;
    let mode = match objects.calculation_mode() {
        Mode::Manual => litchi_xls::CalculationMode::Manual,
        Mode::Automatic => litchi_xls::CalculationMode::Automatic,
        Mode::AutomaticExceptTables => litchi_xls::CalculationMode::AutomaticExceptTables,
    };
    let (written, indices) = leaf::write_projected_with_calculation(
        &book,
        indexed_operands,
        external_links,
        mode,
        objects.full_calculation_on_load(),
        &|sheet| objects.first_page_number(sheet),
        &|sheet, note| shown.binary_search(&(sheet, note)).is_ok(),
    )
    .map_err(map_write_error)?;
    let mut indices = indices.into_iter();
    for finding in written.findings {
        if let leaf::Finding::FeatureFormulaNotEncoded { sheet, item } = finding
            && let Some(index) = indices.next()
        {
            recorder.dropped(
                category_for_item(item),
                Location::SheetObject { sheet, index },
                Reason::FormulaNotTranslatable,
            )?;
        } else if let leaf::Finding::FormulaNotEncoded {
            location: leaf::Location::Cell { sheet, row, column },
            ..
        } = finding
        {
            let cells = &book.sheets[sheet].cells;
            let cached = cells
                .binary_search_by_key(&(row, column), |cell| (cell.row, cell.column))
                .is_ok_and(|i| !matches!(cells[i].value, leaf::Value::Blank));
            let location = Location::Cell { sheet, row, column };
            if cached {
                recorder.degraded(Category::Formulas, location, Reason::CachedValueOnly)?;
            } else {
                recorder.dropped(Category::Formulas, location, Reason::FormulaNotTranslatable)?;
            }
        } else {
            map_finding(finding, recorder)?;
        }
    }
    // Cache diagnostics above still need the translated cells.
    drop(book);
    write_limited(
        recorder.options(),
        |sink| written.package.write_to(sink),
        |error| Error::write(FileFormat::Xls, LeafError::Xls(error)),
    )
}

fn map_write_error(error: leaf::WriteError) -> Error {
    match error {
        leaf::WriteError::Container(error) => Error::write(FileFormat::Xls, LeafError::Cfb(error)),
        leaf::WriteError::Reopen(error) => Error::write(FileFormat::Xls, LeafError::Xls(error)),
        leaf::WriteError::SheetFeatures(error) => Error::write(
            FileFormat::Xls,
            LeafError::Core(litchi_core::Error::from(std::io::Error::other(error))),
        ),
    }
}

pub(in crate::sheet) fn map_finding(
    finding: leaf::Finding,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    match finding {
        leaf::Finding::Shortened {
            limit,
            location,
            value,
            maximum,
        } => recorder.degraded(
            category_for_limit(limit),
            map_location(location),
            Reason::ExceedsTargetLimit {
                limit: map_limit(limit),
                value,
                maximum,
            },
        ),
        leaf::Finding::LimitDropped {
            item,
            limit,
            location,
            value,
            maximum,
        } => recorder.dropped(
            category_for_item(item),
            map_location(location),
            Reason::ExceedsTargetLimit {
                limit: map_limit(limit),
                value,
                maximum,
            },
        ),
        leaf::Finding::FormulaNotEncoded { location, .. } => recorder.degraded(
            Category::Formulas,
            map_location(location),
            Reason::FormulaNotTranslatable,
        ),
        leaf::Finding::NameNotEncoded { index, .. } => recorder.degraded(
            Category::DefinedNames,
            Location::DefinedName { index },
            Reason::FormulaNotTranslatable,
        ),
        leaf::Finding::FeatureFormulaNotEncoded { item, sheet } => recorder.degraded(
            category_for_item(item),
            Location::Sheet { sheet },
            Reason::FormulaNotTranslatable,
        ),
        leaf::Finding::Refused { item, location } => recorder.dropped(
            category_for_item(item),
            map_location(location),
            Reason::NotRepresentable,
        ),
        leaf::Finding::PaletteApproximated => recorder.degraded(
            Category::CellStyles,
            Location::Document,
            Reason::PaletteMapped,
        ),
        leaf::Finding::PropertiesNotWritten => recorder.dropped(
            Category::Metadata,
            Location::Document,
            Reason::NotRepresentable,
        ),
    }
}

fn map_limit(limit: leaf::Limit) -> TargetLimit {
    match limit {
        leaf::Limit::SheetNameLength => TargetLimit::SheetNameLength,
        leaf::Limit::CellFormats => TargetLimit::CellFormats,
        leaf::Limit::Fonts => TargetLimit::Fonts,
        leaf::Limit::NumberFormats => TargetLimit::NumberFormats,
        leaf::Limit::Rows => TargetLimit::Rows,
        leaf::Limit::Columns => TargetLimit::Columns,
        leaf::Limit::CellTextLength => TargetLimit::CellTextLength,
    }
}

fn category_for_limit(limit: leaf::Limit) -> Category {
    match limit {
        leaf::Limit::SheetNameLength => Category::SheetKinds,
        leaf::Limit::CellFormats => Category::CellStyles,
        leaf::Limit::Fonts => Category::Fonts,
        leaf::Limit::NumberFormats => Category::NumberFormats,
        leaf::Limit::Rows | leaf::Limit::Columns => Category::Cells,
        leaf::Limit::CellTextLength => Category::Text,
    }
}

fn category_for_item(item: leaf::Item) -> Category {
    match item {
        leaf::Item::Cells => Category::Cells,
        leaf::Item::Column => Category::Dimensions,
        leaf::Item::Merges => Category::Merges,
        leaf::Item::Validation => Category::DataValidation,
        leaf::Item::ConditionalFormat => Category::ConditionalFormatting,
        leaf::Item::Note => Category::Comments,
        leaf::Item::Hyperlink => Category::Hyperlinks,
        leaf::Item::AutoFilter => Category::AutoFilters,
        leaf::Item::SheetFeatures => Category::Other,
    }
}

fn map_location(location: leaf::Location) -> Location {
    match location {
        leaf::Location::Workbook => Location::Document,
        leaf::Location::Sheet(sheet) => Location::Sheet { sheet },
        leaf::Location::Cell { sheet, row, column } => Location::Cell { sheet, row, column },
        leaf::Location::Column { sheet, column } => Location::Column { sheet, column },
        leaf::Location::DefinedName(index) => Location::DefinedName { index },
    }
}

fn translate_book(
    mut source: model::Workbook,
    objects: &litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<leaf::Book> {
    // A missing workbook view defaults to tab zero, even when it is hidden.
    // Both tab indices in the BIFF8 Window1 record must refer to visible tabs.
    let visible = |sheet: &model::Sheet| sheet.visibility == model::Visibility::Visible;
    if let Some(first) = source.sheets.iter().position(visible) {
        if !source
            .sheets
            .get(source.first_visible_sheet)
            .is_some_and(visible)
        {
            source.first_visible_sheet = first;
        }
        if !source.sheets.get(source.active_sheet).is_some_and(visible) {
            source.active_sheet = first;
        }
    }
    let mut book = leaf::Book {
        sheets: Vec::with_capacity(source.sheets.len()),
        active_sheet: source.active_sheet,
        first_visible_sheet: source.first_visible_sheet,
        date1904: source.date1904,
        names: Vec::with_capacity(source.names.len()),
        styles: translate_styles(&source, recorder)?,
        external_books: source
            .external_books
            .iter()
            .map(|book| leaf::ExternalBook {
                target: book.target.clone(),
                sheets: book.sheets.clone(),
                names: book.names.clone(),
            })
            .collect(),
        properties: source.properties.clone(),
        protection: leaf::WorkbookProtection {
            structure: source.protection.structure,
            windows: source.protection.windows,
            password_hash: source.protection.password_hash,
        },
        palette: source
            .palette
            .as_ref()
            .and_then(|palette| palette.clone().try_into().ok()),
    };
    for (index, name) in std::mem::take(&mut source.names).into_iter().enumerate() {
        book.names.push(leaf::DefinedName {
            name: name.name,
            builtin: name.builtin.map(map_builtin),
            scope: map_name_scope(name.scope),
            hidden: name.hidden,
            function: name.function,
            formula: name.formula,
        });
        if name.comment.is_some() {
            recorder.degraded(
                Category::DefinedNames,
                Location::DefinedName { index },
                Reason::NotRepresentable,
            )?;
        }
    }
    // Transfer formula trees to the BIFF writer. Only shared strings and
    // theme colors are borrowed while the individual sheets are translated.
    for (index, sheet) in std::mem::take(&mut source.sheets).into_iter().enumerate() {
        if sheet.kind != model::SheetKind::Worksheet {
            recorder.degraded(
                Category::SheetKinds,
                Location::Sheet { sheet: index },
                Reason::NotYetSupported,
            )?;
        }
        book.sheets
            .push(translate_sheet(&source, sheet, index, objects, recorder)?);
    }
    Ok(book)
}

fn translate_styles(source: &model::Workbook, recorder: &mut Recorder<'_>) -> Result<leaf::Styles> {
    let styles = &source.styles;
    let mut result = leaf::Styles {
        fonts: Vec::with_capacity(styles.fonts.len()),
        number_formats: styles.number_formats.clone(),
        fills: Vec::with_capacity(styles.fills.len()),
        borders: Vec::with_capacity(styles.borders.len()),
        style_xfs: Vec::with_capacity(styles.style_xfs.len()),
        cell_xfs: Vec::with_capacity(styles.cell_xfs.len()),
        cell_styles: Vec::with_capacity(styles.cell_styles.len()),
    };
    for font in &styles.fonts {
        result.fonts.push(leaf::Font {
            name: font.name.clone(),
            height: font.height,
            bold: font.bold,
            italic: font.italic,
            strike: font.strike,
            outline: font.outline,
            shadow: font.shadow,
            underline: map_underline(font.underline),
            script: map_script(font.script),
            color: map_color(source, font.color),
            family: font.family,
            charset: font.charset,
        });
    }
    for fill in &styles.fills {
        if fill.gradient {
            recorder.degraded(
                Category::CellStyles,
                Location::Document,
                Reason::Approximated,
            )?;
        }
        result.fills.push(leaf::Fill {
            pattern: map_pattern(fill.pattern),
            foreground: map_color(source, fill.foreground),
            background: map_color(source, fill.background),
        });
    }
    for border in &styles.borders {
        result.borders.push(leaf::Border {
            left: map_line(source, border.left),
            right: map_line(source, border.right),
            top: map_line(source, border.top),
            bottom: map_line(source, border.bottom),
            diagonal: map_line(source, border.diagonal),
            diagonal_up: border.diagonal_up,
            diagonal_down: border.diagonal_down,
        });
    }
    result.style_xfs = styles.style_xfs.iter().map(map_xf).collect();
    result.cell_xfs = styles.cell_xfs.iter().map(map_xf).collect();
    result.cell_styles = styles
        .cell_styles
        .iter()
        .map(|style| leaf::CellStyle {
            xf: style.xf,
            kind: style
                .builtin
                .map(|(id, outline_level)| leaf::CellStyleKind::BuiltIn { id, outline_level })
                .unwrap_or_else(|| leaf::CellStyleKind::User(style.name.clone())),
        })
        .collect();
    Ok(result)
}

fn map_xf(xf: &model::Xf) -> leaf::Xf {
    leaf::Xf {
        font: xf.font,
        number_format: xf.number_format,
        fill: xf.fill,
        border: xf.border,
        alignment: leaf::Alignment {
            horizontal: map_halign(xf.alignment.horizontal),
            vertical: map_valign(xf.alignment.vertical),
            wrap: xf.alignment.wrap,
            shrink: xf.alignment.shrink,
            rotation: xf.alignment.rotation,
            indent: xf.alignment.indent,
            reading_order: match xf.alignment.reading_order {
                1 => leaf::ReadingOrder::LeftToRight,
                2 => leaf::ReadingOrder::RightToLeft,
                _ => leaf::ReadingOrder::Context,
            },
        },
        locked: xf.locked,
        hidden: xf.hidden,
        quote_prefix: xf.quote_prefix,
        parent: xf.parent,
    }
}

fn translate_sheet(
    source: &model::Workbook,
    sheet: model::Sheet,
    sheet_index: usize,
    objects: &litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<leaf::Sheet> {
    let mut result = leaf::Sheet {
        name: sheet.name,
        visibility: map_visibility(sheet.visibility),
        tab_color: sheet.tab_color.map(|color| map_color(source, color)),
        cells: Vec::with_capacity(sheet.cells.len()),
        rows: sheet
            .rows
            .iter()
            .map(|(row, info)| {
                (
                    *row,
                    leaf::RowInfo {
                        height: info.height,
                        hidden: info.hidden,
                        outline: info.outline,
                        collapsed: info.collapsed,
                        xf: info.xf,
                    },
                )
            })
            .collect(),
        columns: sheet
            .columns
            .iter()
            .map(|info| leaf::ColumnInfo {
                first: info.first,
                last: info.last,
                width: info.width,
                hidden: info.hidden,
                outline: info.outline,
                collapsed: info.collapsed,
                xf: info.xf,
            })
            .collect(),
        merges: sheet.merges.iter().map(|range| map_range(*range)).collect(),
        default_row_height: sheet.default_row_height,
        default_column_width: sheet.default_column_width,
        outline_below: sheet.outline_below,
        outline_right: sheet.outline_right,
        view: map_view(&sheet.view),
        hyperlinks: sheet.hyperlinks.iter().map(map_hyperlink).collect(),
        notes: Vec::new(),
        page_setup: map_page_setup(&sheet.page_setup),
        protection: leaf::SheetProtection {
            protected: sheet.protection.protected,
            objects: sheet.protection.objects,
            scenarios: sheet.protection.scenarios,
            password_hash: sheet.protection.password_hash,
        },
        autofilter: sheet.autofilter.map(map_range),
        validations: sheet.validations.iter().map(map_validation).collect(),
        conditional_formats: conditional_formats(
            source,
            &sheet.conditional_formats,
            sheet_index,
            objects,
        ),
    };
    for format in &sheet.conditional_formats {
        if loses_format(&format.style) {
            let location =
                format
                    .ranges
                    .first()
                    .map_or(Location::Sheet { sheet: sheet_index }, |range| {
                        Location::Range {
                            sheet: sheet_index,
                            first_row: range.first_row,
                            last_row: range.last_row,
                            first_column: range.first_column,
                            last_column: range.last_column,
                        }
                    });
            let kind = Category::ConditionalFormatting;
            recorder.degraded(kind, location, Reason::Approximated)?;
        }
    }
    for comment in &sheet.comments {
        let author = if comment.author.is_empty() {
            recorder.degraded(
                Category::Comments,
                Location::Cell {
                    sheet: sheet_index,
                    row: comment.row,
                    column: comment.column,
                },
                Reason::CommentAuthorNormalized,
            )?;
            " ".to_owned()
        } else {
            comment.author.clone()
        };
        result.notes.push(leaf::Note {
            row: comment.row,
            column: comment.column,
            author,
            text: comment.text.clone(),
        });
    }
    for cell in sheet.cells {
        result.cells.push(leaf::Cell {
            row: cell.row,
            column: cell.column,
            xf: cell.xf,
            value: map_value(source, &cell.value),
            formula: cell.formula.map(|formula| {
                Box::new(leaf::Formula {
                    expr: formula.expr,
                    kind: match formula.kind {
                        model::FormulaKind::Normal => leaf::FormulaKind::Normal,
                        model::FormulaKind::Array(range) => {
                            leaf::FormulaKind::Array(map_range(range))
                        },
                    },
                })
            }),
        });
    }
    Ok(result)
}

fn map_range(range: model::Range) -> leaf::Range {
    leaf::Range::new(
        range.first_row,
        range.first_column,
        range.last_row,
        range.last_column,
    )
}

fn map_value(source: &model::Workbook, value: &model::Value) -> leaf::Value {
    match value {
        model::Value::Blank => leaf::Value::Blank,
        model::Value::Number(value) => leaf::Value::Number(*value),
        model::Value::Text(index) => leaf::Value::Text(
            source
                .strings
                .get(*index as usize)
                .map(|text| leaf::RichText {
                    text: text.text.clone(),
                    runs: text
                        .runs
                        .iter()
                        .map(|run| leaf::Run {
                            start: run.start,
                            font: run.font,
                        })
                        .collect(),
                })
                .unwrap_or_else(|| leaf::RichText::plain(String::new())),
        ),
        model::Value::Bool(value) => leaf::Value::Bool(*value),
        model::Value::Error(error) => leaf::Value::Error(*error),
    }
}

fn map_view(view: &model::SheetView) -> leaf::SheetView {
    leaf::SheetView {
        selected: view.selected,
        gridlines: view.gridlines,
        headers: view.headers,
        zeros: view.zeros,
        right_to_left: view.right_to_left,
        formulas: view.formulas,
        page_layout_break: view.page_layout_break,
        zoom: view.zoom,
        top_row: view.top_row,
        left_column: view.left_column,
        pane: view.pane.map(|pane| match pane {
            model::Pane::Frozen {
                rows,
                columns,
                top_row,
                left_column,
            } => leaf::Pane::Frozen {
                rows,
                columns,
                top_row,
                left_column,
            },
            model::Pane::Split {
                x,
                y,
                top_row,
                left_column,
            } => leaf::Pane::Split {
                x,
                y,
                top_row,
                left_column,
            },
        }),
        active_cell: view.active_cell,
        selection: view
            .selection
            .iter()
            .map(|range| map_range(*range))
            .collect(),
    }
}

fn map_page_setup(setup: &model::PageSetup) -> leaf::PageSetup {
    leaf::PageSetup {
        paper_size: setup.paper_size,
        scale: setup.scale,
        fit_width: setup.fit_width,
        fit_height: setup.fit_height,
        orientation: setup.landscape.map(|landscape| {
            if landscape {
                leaf::Orientation::Landscape
            } else {
                leaf::Orientation::Portrait
            }
        }),
        margins: setup.margins.map(|margins| leaf::Margins {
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
        header: setup.header.clone(),
        footer: setup.footer.clone(),
        fit_to_page: setup.fit_to_page,
        row_breaks: setup.row_breaks.clone(),
        column_breaks: setup.column_breaks.clone(),
    }
}

fn map_hyperlink(link: &model::Hyperlink) -> leaf::Hyperlink {
    leaf::Hyperlink {
        range: map_range(link.range),
        target: link.target.clone(),
        location: link.location.clone(),
        display: link.display.clone(),
        tooltip: link.tooltip.clone(),
    }
}

fn map_validation(validation: &model::Validation) -> leaf::Validation {
    leaf::Validation {
        ranges: validation
            .ranges
            .iter()
            .map(|range| map_range(*range))
            .collect(),
        kind: match validation.kind {
            model::DvKind::Any => leaf::ValidationKind::Any,
            model::DvKind::Whole => leaf::ValidationKind::Whole,
            model::DvKind::Decimal => leaf::ValidationKind::Decimal,
            model::DvKind::List => leaf::ValidationKind::List,
            model::DvKind::Date => leaf::ValidationKind::Date,
            model::DvKind::Time => leaf::ValidationKind::Time,
            model::DvKind::TextLength => leaf::ValidationKind::TextLength,
            model::DvKind::Custom => leaf::ValidationKind::Custom,
        },
        operator: map_compare(validation.operator),
        error_style: match validation.error_style {
            1 => leaf::ErrorStyle::Warning,
            2 => leaf::ErrorStyle::Information,
            _ => leaf::ErrorStyle::Stop,
        },
        allow_blank: validation.allow_blank,
        show_dropdown: validation.show_dropdown,
        show_input: validation.show_input,
        show_error: validation.show_error,
        prompt_title: validation.prompt_title.clone(),
        prompt: validation.prompt.clone(),
        error_title: validation.error_title.clone(),
        error: validation.error.clone(),
        formula1: validation.formula1.clone(),
        formula2: validation.formula2.clone(),
    }
}

/// Whether [`map_conditional`] leaves a part of the style out: BIFF8 rules
/// keep a font and a fill, and the source gives no theme to resolve colors
/// with.
pub(in crate::sheet) fn loses_format(style: &model::Dxf) -> bool {
    let theme = |color: &model::Color| matches!(color, model::Color::Theme { .. });
    style.border.is_some()
        || style.number_format.is_some()
        || style.font_color.as_ref().is_some_and(theme)
        || style.fill.as_ref().is_some_and(|fill| {
            fill.gradient || fill.pattern != model::Pattern::Solid || theme(&fill.foreground)
        })
}

/// Classic rules and icon sets in the order of their priorities. The reader
/// admits only icon sets that have a BIFF8 form.
fn conditional_formats(
    source: &model::Workbook,
    formats: &[model::ConditionalFormat],
    sheet_index: usize,
    objects: &litchi_xlsx::authoring::ObjectParts,
) -> Vec<leaf::ConditionalFormat> {
    let mut visuals = objects.visual_rules(sheet_index).peekable();
    let mut out = Vec::with_capacity(formats.len());
    for index in 0..=formats.len() {
        while let Some((_, ranges, rule, stop_if_true)) = visuals.next_if(|rule| rule.0 == index) {
            out.extend(
                super::visual::leaf_icons(rule).map(|rule| leaf::ConditionalFormat {
                    ranges: ranges.iter().map(|range| map_range(*range)).collect(),
                    rule,
                    style: leaf::FormatStyle::default(),
                    stop_if_true,
                }),
            );
        }
        out.extend(
            formats
                .get(index)
                .map(|format| map_conditional(source, format)),
        );
    }
    out
}

fn map_conditional(
    source: &model::Workbook,
    format: &model::ConditionalFormat,
) -> leaf::ConditionalFormat {
    leaf::ConditionalFormat {
        ranges: format
            .ranges
            .iter()
            .map(|range| map_range(*range))
            .collect(),
        rule: match &format.rule {
            model::CfRule::CellIs { operator, formulas } => leaf::FormatRule::CellIs {
                operator: map_compare(*operator),
                formulas: formulas.clone(),
            },
            model::CfRule::Expression(expression) => {
                leaf::FormatRule::Expression(expression.clone())
            },
            model::CfRule::Top { top, percent, rank } => leaf::FormatRule::Top {
                top: *top,
                percent: *percent,
                rank: *rank,
            },
        },
        style: leaf::FormatStyle {
            font_color: format
                .style
                .font_color
                .map(|color| map_color(source, color)),
            bold: format.style.bold,
            italic: format.style.italic,
            strike: format.style.strike,
            underline: format.style.underline.map(map_underline),
            fill: format.style.fill.as_ref().and_then(|fill| {
                (fill.pattern == model::Pattern::Solid).then(|| map_color(source, fill.foreground))
            }),
        },
        stop_if_true: format.stop_if_true,
    }
}

fn map_compare(value: model::CompareOp) -> leaf::CompareOp {
    match value {
        model::CompareOp::Between => leaf::CompareOp::Between,
        model::CompareOp::NotBetween => leaf::CompareOp::NotBetween,
        model::CompareOp::Equal => leaf::CompareOp::Equal,
        model::CompareOp::NotEqual => leaf::CompareOp::NotEqual,
        model::CompareOp::Greater => leaf::CompareOp::Greater,
        model::CompareOp::Less => leaf::CompareOp::Less,
        model::CompareOp::GreaterOrEqual => leaf::CompareOp::GreaterOrEqual,
        model::CompareOp::LessOrEqual => leaf::CompareOp::LessOrEqual,
    }
}

fn map_name_scope(scope: model::NameScope) -> leaf::NameScope {
    match scope {
        model::NameScope::Workbook => leaf::NameScope::Workbook,
        model::NameScope::Sheet(index) => leaf::NameScope::Sheet(index),
    }
}

fn map_builtin(value: model::BuiltinName) -> litchi_xls::BuiltInName {
    match value {
        model::BuiltinName::ConsolidateArea => litchi_xls::BuiltInName::ConsolidateArea,
        model::BuiltinName::AutoOpen => litchi_xls::BuiltInName::AutoOpen,
        model::BuiltinName::AutoClose => litchi_xls::BuiltInName::AutoClose,
        model::BuiltinName::Extract => litchi_xls::BuiltInName::Extract,
        model::BuiltinName::Database => litchi_xls::BuiltInName::Database,
        model::BuiltinName::Criteria => litchi_xls::BuiltInName::Criteria,
        model::BuiltinName::PrintArea => litchi_xls::BuiltInName::PrintArea,
        model::BuiltinName::PrintTitles => litchi_xls::BuiltInName::PrintTitles,
        model::BuiltinName::Recorder => litchi_xls::BuiltInName::Recorder,
        model::BuiltinName::DataForm => litchi_xls::BuiltInName::DataForm,
        model::BuiltinName::AutoActivate => litchi_xls::BuiltInName::AutoActivate,
        model::BuiltinName::AutoDeactivate => litchi_xls::BuiltInName::AutoDeactivate,
        model::BuiltinName::SheetTitle => litchi_xls::BuiltInName::SheetTitle,
        model::BuiltinName::FilterDatabase => litchi_xls::BuiltInName::FilterDatabase,
    }
}

fn map_visibility(value: model::Visibility) -> leaf::Visibility {
    match value {
        model::Visibility::Visible => leaf::Visibility::Visible,
        model::Visibility::Hidden => leaf::Visibility::Hidden,
        model::Visibility::VeryHidden => leaf::Visibility::VeryHidden,
    }
}

fn map_halign(value: model::HAlign) -> leaf::HAlign {
    match value {
        model::HAlign::General => leaf::HAlign::General,
        model::HAlign::Left => leaf::HAlign::Left,
        model::HAlign::Center => leaf::HAlign::Center,
        model::HAlign::Right => leaf::HAlign::Right,
        model::HAlign::Fill => leaf::HAlign::Fill,
        model::HAlign::Justify => leaf::HAlign::Justify,
        model::HAlign::CenterContinuous => leaf::HAlign::CenterContinuous,
        model::HAlign::Distributed => leaf::HAlign::Distributed,
    }
}

fn map_valign(value: model::VAlign) -> leaf::VAlign {
    match value {
        model::VAlign::Top => leaf::VAlign::Top,
        model::VAlign::Center => leaf::VAlign::Center,
        model::VAlign::Bottom => leaf::VAlign::Bottom,
        model::VAlign::Justify => leaf::VAlign::Justify,
        model::VAlign::Distributed => leaf::VAlign::Distributed,
    }
}

fn map_color(source: &model::Workbook, value: model::Color) -> leaf::Color {
    match value {
        model::Color::Auto => leaf::Color::Auto,
        model::Color::Indexed(index) => leaf::Color::Indexed(index),
        model::Color::Rgb(rgb) => leaf::Color::Rgb(rgb),
        model::Color::Theme { slot, tint } => source
            .theme_colors
            .as_ref()
            .and_then(|colors| colors.get(usize::from(slot)).copied())
            .map(|rgb| leaf::Color::Rgb(crate::sheet::numfmt::apply_tint(rgb, tint)))
            .unwrap_or(leaf::Color::Auto),
    }
}

fn map_line(source: &model::Workbook, line: model::Line) -> leaf::Line {
    leaf::Line {
        style: map_line_style(line.style),
        color: map_color(source, line.color),
    }
}

fn map_line_style(value: model::LineStyle) -> leaf::LineStyle {
    match value {
        model::LineStyle::None => leaf::LineStyle::None,
        model::LineStyle::Thin => leaf::LineStyle::Thin,
        model::LineStyle::Medium => leaf::LineStyle::Medium,
        model::LineStyle::Dashed => leaf::LineStyle::Dashed,
        model::LineStyle::Dotted => leaf::LineStyle::Dotted,
        model::LineStyle::Thick => leaf::LineStyle::Thick,
        model::LineStyle::Double => leaf::LineStyle::Double,
        model::LineStyle::Hair => leaf::LineStyle::Hair,
        model::LineStyle::MediumDashed => leaf::LineStyle::MediumDashed,
        model::LineStyle::DashDot => leaf::LineStyle::DashDot,
        model::LineStyle::MediumDashDot => leaf::LineStyle::MediumDashDot,
        model::LineStyle::DashDotDot => leaf::LineStyle::DashDotDot,
        model::LineStyle::MediumDashDotDot => leaf::LineStyle::MediumDashDotDot,
        model::LineStyle::SlantDashDot => leaf::LineStyle::SlantDashDot,
    }
}

fn map_pattern(value: model::Pattern) -> leaf::Pattern {
    match value {
        model::Pattern::None => leaf::Pattern::None,
        model::Pattern::Solid => leaf::Pattern::Solid,
        model::Pattern::MediumGray => leaf::Pattern::MediumGray,
        model::Pattern::DarkGray => leaf::Pattern::DarkGray,
        model::Pattern::LightGray => leaf::Pattern::LightGray,
        model::Pattern::DarkHorizontal => leaf::Pattern::DarkHorizontal,
        model::Pattern::DarkVertical => leaf::Pattern::DarkVertical,
        model::Pattern::DarkDown => leaf::Pattern::DarkDown,
        model::Pattern::DarkUp => leaf::Pattern::DarkUp,
        model::Pattern::DarkGrid => leaf::Pattern::DarkGrid,
        model::Pattern::DarkTrellis => leaf::Pattern::DarkTrellis,
        model::Pattern::LightHorizontal => leaf::Pattern::LightHorizontal,
        model::Pattern::LightVertical => leaf::Pattern::LightVertical,
        model::Pattern::LightDown => leaf::Pattern::LightDown,
        model::Pattern::LightUp => leaf::Pattern::LightUp,
        model::Pattern::LightGrid => leaf::Pattern::LightGrid,
        model::Pattern::LightTrellis => leaf::Pattern::LightTrellis,
        model::Pattern::Gray125 => leaf::Pattern::Gray125,
        model::Pattern::Gray0625 => leaf::Pattern::Gray0625,
    }
}

fn map_underline(value: model::Underline) -> leaf::Underline {
    match value {
        model::Underline::None => leaf::Underline::None,
        model::Underline::Single => leaf::Underline::Single,
        model::Underline::Double => leaf::Underline::Double,
        model::Underline::SingleAccounting => leaf::Underline::SingleAccounting,
        model::Underline::DoubleAccounting => leaf::Underline::DoubleAccounting,
    }
}

fn map_script(value: model::Script) -> leaf::Script {
    match value {
        model::Script::Baseline => leaf::Script::Baseline,
        model::Script::Superscript => leaf::Script::Superscript,
        model::Script::Subscript => leaf::Script::Subscript,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn leaf_reopen_errors_are_propagated_as_xls_write_errors() {
        let error = map_write_error(leaf::WriteError::Reopen(
            litchi_xls::package::Error::InvalidData("reopen regression"),
        ));
        assert!(matches!(
            error,
            Error::Write {
                format: FileFormat::Xls,
                source: LeafError::Xls(_),
            }
        ));
    }
}
