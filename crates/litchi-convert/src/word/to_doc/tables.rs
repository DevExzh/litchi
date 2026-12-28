//! Tables of the DOC target: body, nested, and header or footer tables.

use litchi_doc::parts::tap::{
    BorderStyle as TapBorder, CellBorders, CellShading, CellSpacing, CellSpacingSource,
    TableJustification, TableWidth, TextDirection, VerticalAlignment, VerticalMergeStatus,
    WidthType,
};
use litchi_doc::writer::{
    HeaderFooterBlock, HeaderFooterParagraph, HeaderFooterTable, HeaderFooterTableCell,
    HeaderFooterTableRow, TableBorders as TapBorders, TableCell, TableRow,
};

use super::formatting::{border_type, pattern};
use super::{Writer, paragraph_output_length, write_error};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Story};
use crate::word::model::{
    Block, Border, BorderStyle, Cell, CellTextDirection, CellVerticalAlign, Inline, Paragraph, Row,
    RowHeight, Shading, Table, TableAlignment, TableProps, VerticalMerge, Width,
};
use crate::word::table_format;

/// The widest table a DOC row holds, in cells.
const MAX_TABLE_COLUMNS: usize = 63;

fn tap_border(border: Border) -> TapBorder {
    TapBorder {
        width: border.width,
        color: border.color.map(|color| (color.r, color.g, color.b)),
        border_type: border_type(border.style).0,
        spacing: border.space,
        shadow: border.shadow,
        frame: false,
    }
}

pub(super) fn cell_shading(shading: Shading) -> CellShading {
    CellShading {
        foreground_color: shading.color.map(|color| (color.r, color.g, color.b)),
        background_color: shading.fill.map(|color| (color.r, color.g, color.b)),
        pattern: pattern(shading.pattern.0),
    }
}

fn span(cell: &Cell) -> usize {
    usize::from(cell.props.grid_span.max(1))
}

/// The layout of a table while its rows are lowered in order.
struct Grid {
    table: TableProps,
    widths: Vec<u16>,
    /// Every row so far repeats as a heading.
    heading: bool,
    /// The columns inside a vertically merged cell.
    merging: Vec<bool>,
}

impl Grid {
    fn new(writer: &mut Writer<'_, '_, '_>, table: &Table, maximum: usize) -> Self {
        let columns = columns(table).clamp(1, maximum);
        let widths: Vec<u16> = (0..columns)
            .map(|column| {
                table
                    .grid
                    .get(column)
                    .and_then(|width| u16::try_from(*width).ok())
                    .filter(|width| *width > 0)
                    .unwrap_or(u16::try_from(8640 / columns).unwrap_or(1440))
            })
            .collect();
        let mut props = table_format::effective(writer.model, &table.props);
        // The indent and the columns share the range of a DOC position.
        let mut width: i32 = widths.iter().copied().map(i32::from).sum();
        if let Some(Width::Twips(preferred)) = props.width {
            width = width.max(preferred);
        }
        if props
            .indent
            .is_some_and(|indent| i64::from(indent) + i64::from(width) > 31_680)
        {
            props.indent = None;
            writer.lost.note(Category::Tables, "table indent");
        }
        Self {
            table: props,
            widths,
            heading: true,
            merging: vec![false; columns],
        }
    }

    fn columns(&self) -> usize {
        self.widths.len()
    }
}

/// Include DOC's structural marks without dropping any text paragraph.
pub(in crate::word) fn append_table_text(
    table: &Table,
    main: bool,
    form: crate::word::Form,
    fields: &mut Vec<bool>,
    text: &mut String,
) {
    use crate::word::{Form, append_model_blocks};
    let width = columns(table).max(1);
    if width > MAX_TABLE_COLUMNS {
        // The DOC writer flattens an oversized table to its paragraphs.
        for row in &table.rows {
            for cell in &row.cells {
                append_model_blocks(&cell.blocks, main, Form::Story, fields, text);
            }
        }
        return;
    }
    for row in &table.rows {
        let mut remaining = width;
        for cell in &row.cells {
            let blocks = &cell.blocks;
            if blocks.iter().any(|block| matches!(block, Block::Table(_))) {
                // The outer cell's paragraphs precede its nested tables.
                // The last cell mark has its own paragraph after those tables.
                let mut has_paragraph = false;
                for block in blocks {
                    if matches!(block, Block::Paragraph(_)) {
                        has_paragraph = true;
                        append_model_blocks(
                            std::slice::from_ref(block),
                            main,
                            Form::DocCell,
                            fields,
                            text,
                        );
                    }
                }
                if !has_paragraph {
                    text.push('\r');
                }
                for block in blocks {
                    if let Block::Table(child) = block {
                        append_table_text(child, main, Form::DocCell, fields, text);
                    }
                }
                text.push('\r');
            } else if blocks.is_empty() {
                text.push('\r');
            } else {
                append_model_blocks(blocks, main, Form::DocCell, fields, text);
            }
            let count = span(cell).min(remaining);
            remaining -= count;
            text.extend(std::iter::repeat_n('\r', count.saturating_sub(1)));
        }
        // Pad the row, then count the separate row-end mark.
        text.extend(std::iter::repeat_n('\r', remaining + 1));
    }
    if form == Form::DocBody && !table.rows.is_empty() {
        text.push('\r');
    }
}

fn columns(table: &Table) -> usize {
    table
        .rows
        .iter()
        .map(|row| row.cells.iter().map(span).sum::<usize>())
        .max()
        .unwrap_or(1)
}

fn text_direction(direction: CellTextDirection) -> TextDirection {
    match direction {
        CellTextDirection::LeftToRightTopToBottom => TextDirection::LrTb,
        CellTextDirection::TopToBottomRightToLeft
        | CellTextDirection::TopToBottomRightToLeftRotated => TextDirection::TbRl,
        CellTextDirection::BottomToTopLeftToRight => TextDirection::BtLr,
        CellTextDirection::LeftToRightTopToBottomRotated => TextDirection::LrBt,
        CellTextDirection::TopToBottomLeftToRightRotated => TextDirection::TbLr,
    }
}

/// Switches off the line of the table between the parts of a merged cell.
const NO_BORDER: Border = Border {
    style: BorderStyle::None,
    width: 0,
    space: 0,
    color: None,
    shadow: false,
};

impl Writer<'_, '_, '_> {
    /// The properties of `row` and of its cells, one for every grid column.
    fn table_row(&mut self, grid: &mut Grid, row: &Row) -> TableRow {
        let mut formatting = self.row_properties(&grid.table);
        grid.heading &= row.props.header;
        formatting.is_header = grid.heading;
        formatting.allow_break = !row.props.cant_split;
        formatting.height = match row.props.height {
            Some(RowHeight::AtLeast(value)) => i16::try_from(value).unwrap_or(i16::MAX),
            Some(RowHeight::Exact(value)) => -i16::try_from(value).unwrap_or(i16::MAX),
            None => 0,
        };
        let mut column = 0;
        for cell in &row.cells {
            for part in 0..span(cell) {
                if column >= grid.columns() {
                    break;
                }
                // Word takes the borders of a merged cell from its first
                // part.
                let mut doc_cell = self.cell_properties(&grid.table, cell);
                if part > 0 {
                    doc_cell.borders.left = Some(tap_border(NO_BORDER));
                }
                doc_cell.width = grid.widths[column];
                doc_cell.merged = part > 0;
                let merging = &mut grid.merging[column];
                doc_cell.vertical_merge = match cell.props.vertical_merge {
                    Some(VerticalMerge::Continue) if *merging => VerticalMergeStatus::Merged,
                    Some(_) => VerticalMergeStatus::First,
                    None => VerticalMergeStatus::None,
                };
                *merging = cell.props.vertical_merge.is_some();
                formatting.cells.push(doc_cell);
                column += 1;
            }
        }
        for column in column..grid.columns() {
            grid.merging[column] = false;
            formatting.cells.push(TableCell {
                width: grid.widths[column],
                ..Default::default()
            });
        }
        formatting
    }

    fn row_properties(&mut self, table: &TableProps) -> TableRow {
        // Values outside the range of a DOC table are dropped one by one.
        let mut within = |value: i32, range: std::ops::RangeInclusive<i32>, name| {
            let held = range.contains(&value);
            if !held {
                self.lost.note(Category::Tables, name);
            }
            i16::try_from(value).ok().filter(|_| held)
        };
        let twips = |value| TableWidth {
            value,
            width_type: WidthType::Twips,
        };
        let preferred_width = match table.width {
            Some(Width::Twips(value)) if value != 0 => {
                within(value, 1..=31_680, "table width").map(twips)
            },
            Some(Width::Percent(value)) if value != 0 => within(value, 1..=30_000, "table width")
                .map(|value| TableWidth {
                    value,
                    width_type: WidthType::Percentage,
                }),
            _ => None,
        };
        let border = |border: Option<Border>| border.map(tap_border);
        TableRow {
            justification: match table.alignment {
                Some(TableAlignment::Center) => TableJustification::Center,
                Some(TableAlignment::Right) => TableJustification::Right,
                Some(TableAlignment::Left) | None => TableJustification::Left,
            },
            preferred_width,
            auto_fit: !table.fixed_layout,
            preferred_indent: table
                .indent
                .filter(|indent| *indent != 0)
                .and_then(|indent| within(indent, -31_560..=31_680, "table indent"))
                .map(twips),
            right_to_left: table.bidi_visual,
            cell_spacing: table
                .cell_spacing
                .filter(|spacing| *spacing > 0)
                .and_then(|spacing| within(spacing, 1..=15_840, "table cell spacing"))
                .map(|spacing| CellSpacing {
                    width: spacing.unsigned_abs(),
                    source: CellSpacingSource::Explicit,
                }),
            borders: TapBorders {
                top: border(table.borders.top),
                left: border(table.borders.left),
                bottom: border(table.borders.bottom),
                right: border(table.borders.right),
                horizontal: border(table.borders.inside_horizontal),
                vertical: border(table.borders.inside_vertical),
            },
            ..TableRow::default()
        }
    }

    fn cell_properties(&mut self, table: &TableProps, cell: &Cell) -> TableCell {
        let props = table_format::cell(table, &cell.props);
        let margin = |value: Option<i32>| {
            value
                .and_then(|value| u16::try_from(value).ok())
                .filter(|value| *value <= 31_680)
        };
        if props.text_direction == Some(CellTextDirection::TopToBottomRightToLeftRotated) {
            self.lost.note(Category::Tables, "cell text direction");
        }
        TableCell {
            vertical_alignment: match props.vertical_align {
                Some(CellVerticalAlign::Center) => VerticalAlignment::Center,
                Some(CellVerticalAlign::Bottom) => VerticalAlignment::Bottom,
                Some(CellVerticalAlign::Top) | None => VerticalAlignment::Top,
            },
            text_direction: props
                .text_direction
                .map_or(TextDirection::LrTb, text_direction),
            // The row holds the borders of the table.
            borders: CellBorders {
                top: props.borders.top.map(tap_border),
                left: props.borders.left.map(tap_border),
                bottom: props.borders.bottom.map(tap_border),
                right: props.borders.right.map(tap_border),
                diagonal_down: None,
                diagonal_up: None,
            },
            shading: props.shading.map(cell_shading),
            no_wrap: props.no_wrap,
            fit_text: props.fit_text,
            padding_top: margin(props.margins.top),
            padding_left: margin(props.margins.left),
            padding_bottom: margin(props.margins.bottom),
            padding_right: margin(props.margins.right),
            ..TableCell::default()
        }
    }

    pub(super) fn table(&mut self, table: &Table, index: usize) -> Result<()> {
        let location = Location::Table { index };
        let columns = columns(table);
        if table.rows.is_empty() {
            return Ok(());
        }
        if columns > MAX_TABLE_COLUMNS {
            // Keep the cell text as paragraphs.
            self.loss_once(
                Category::Tables,
                location,
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::TableColumns,
                    value: columns as u64,
                    maximum: MAX_TABLE_COLUMNS as u64,
                },
            )?;
            let paragraphs: Vec<Paragraph> = self
                .cell_paragraphs(
                    &table
                        .rows
                        .iter()
                        .flat_map(|row| {
                            row.cells
                                .iter()
                                .flat_map(|cell| cell.blocks.iter().cloned())
                        })
                        .collect::<Vec<_>>(),
                    location,
                )?
                .into_iter()
                .cloned()
                .collect();
            for (offset, paragraph) in paragraphs.iter().enumerate() {
                self.main_paragraph(paragraph, index + offset)?;
            }
            return Ok(());
        }
        let mut grid = Grid::new(self, table, MAX_TABLE_COLUMNS);
        let columns = grid.columns();
        let table_index = self
            .builder
            .add_table_in_flow(table.rows.len(), columns)
            .map_err(write_error)?;
        for (row_index, row) in table.rows.iter().enumerate() {
            let formatting = self.table_row(&mut grid, row);
            if self
                .builder
                .set_table_row_formatting(table_index, row_index, formatting)
                .is_err()
            {
                self.loss_once(Category::Tables, location, Reason::Approximated)?;
            }
            let mut column = 0usize;
            for cell in &row.cells {
                let span = span(cell);
                if column >= columns {
                    self.loss_once(
                        Category::Tables,
                        location,
                        Reason::ExceedsTargetLimit {
                            limit: crate::report::TargetLimit::TableColumns,
                            value: columns as u64 + 1,
                            maximum: MAX_TABLE_COLUMNS as u64,
                        },
                    )?;
                    break;
                }
                let mut paragraph_number = 0usize;
                let mut nested_seen = false;
                for block in &cell.blocks {
                    let Block::Paragraph(paragraph) = block else {
                        if let Block::Table(nested) = block {
                            nested_seen = true;
                            self.nested_table(table_index, row_index, column, nested, location)?;
                        }
                        continue;
                    };
                    if nested_seen {
                        self.loss_once(Category::Tables, location, Reason::Approximated)?;
                    }
                    if paragraph.inlines.iter().any(|inline| {
                        matches!(inline, Inline::Picture(picture) if picture.floating.is_some())
                    }) {
                        self.recorder.degraded(
                            Category::Images,
                            Location::TableCell {
                                table: index,
                                row: row_index,
                                column,
                            },
                            Reason::Approximated,
                        )?;
                    }
                    let (items, formatting) =
                        self.paragraph_items(paragraph, Story::Main, index, false)?;
                    self.cp += paragraph_output_length(paragraph) + 1;
                    let result = if paragraph_number == 0 {
                        self.builder.set_table_cell_paragraph_items(
                            table_index,
                            row_index,
                            column,
                            items,
                            formatting,
                        )
                    } else {
                        self.builder.append_table_cell_paragraph_items(
                            table_index,
                            row_index,
                            column,
                            items,
                            formatting,
                        )
                    };
                    result.map_err(write_error)?;
                    paragraph_number += 1;
                }
                if paragraph_number == 0 && !nested_seen {
                    self.cp += 1;
                }
                // Merged continuation cells hold one empty paragraph each.
                self.cp += u32::try_from(span.saturating_sub(1)).unwrap_or(0);
                column += span;
            }
            for _ in column..columns {
                self.cp += 1;
            }
            // The row-end mark.
            self.cp += 1;
        }
        // The paragraph the writer adds after each table.
        self.cp += 1;
        self.recorder.converted(Category::Tables, 1);
        Ok(())
    }

    fn nested_table(
        &mut self,
        parent_table: usize,
        parent_row: usize,
        parent_column: usize,
        table: &Table,
        location: Location,
    ) -> Result<()> {
        let root = litchi_doc::writer::Builder::table_path(parent_table);
        self.nested_table_path(&root, parent_row, parent_column, table, location, 1)
    }

    fn nested_table_path(
        &mut self,
        parent: &litchi_doc::writer::TablePath,
        parent_row: usize,
        parent_column: usize,
        table: &Table,
        location: Location,
        depth: usize,
    ) -> Result<()> {
        if depth > 8 {
            for cell in table.rows.iter().flat_map(|row| &row.cells) {
                self.skipped_notes(&cell.blocks)?;
            }
            self.loss_once(Category::Tables, location, Reason::FlattenedToText)?;
            return Ok(());
        }
        if table.rows.is_empty() {
            return Ok(());
        }
        let mut grid = Grid::new(self, table, MAX_TABLE_COLUMNS);
        let columns = grid.columns();
        let mut prepared = Vec::with_capacity(table.rows.len());
        for (row_index, row) in table.rows.iter().enumerate() {
            let row_formatting = self.table_row(&mut grid, row);
            let mut prepared_cells = Vec::new();
            let mut column = 0;
            for cell in &row.cells {
                let span = span(cell);
                if column >= columns {
                    self.skipped_notes(&cell.blocks)?;
                    continue;
                }
                let paragraphs = cell
                    .blocks
                    .iter()
                    .filter_map(|block| match block {
                        Block::Paragraph(paragraph) => Some(paragraph),
                        Block::Table(_) => None,
                    })
                    .collect::<Vec<_>>();
                let child_tables = cell
                    .blocks
                    .iter()
                    .filter_map(|block| match block {
                        Block::Table(table) => Some(table),
                        Block::Paragraph(_) => None,
                    })
                    .collect::<Vec<_>>();
                let mut prepared_paragraphs = Vec::new();
                for paragraph in paragraphs {
                    let (items, paragraph_formatting) = self.paragraph_items(
                        paragraph,
                        Story::Main,
                        parent_row + row_index,
                        false,
                    )?;
                    prepared_paragraphs.push((items, paragraph_formatting));
                }
                prepared_cells.push((column, prepared_paragraphs, child_tables));
                column += span;
            }
            prepared.push((row_formatting, prepared_cells));
        }
        let current = self
            .builder
            .add_nested_table_path_in_cell(
                parent,
                parent_row,
                parent_column,
                table.rows.len(),
                columns,
            )
            .map_err(write_error)?;
        for (row_index, (formatting, cells)) in prepared.into_iter().enumerate() {
            self.builder
                .set_table_path_row_formatting(&current, row_index, formatting)
                .map_err(write_error)?;
            for (column, paragraphs, children) in cells {
                for (number, (items, paragraph_formatting)) in paragraphs.into_iter().enumerate() {
                    let result = if number == 0 {
                        self.builder.set_table_path_cell_paragraph_items(
                            &current,
                            row_index,
                            column,
                            items,
                            paragraph_formatting,
                        )
                    } else {
                        self.builder.append_table_path_cell_paragraph_items(
                            &current,
                            row_index,
                            column,
                            items,
                            paragraph_formatting,
                        )
                    };
                    result.map_err(write_error)?;
                }
                for child in children {
                    self.nested_table_path(
                        &current,
                        row_index,
                        column,
                        child,
                        location,
                        depth + 1,
                    )?;
                }
            }
        }
        self.recorder.converted(Category::Tables, 1);
        Ok(())
    }

    /// A cell's paragraphs, flattening nested tables.
    pub(super) fn cell_paragraphs<'b>(
        &mut self,
        blocks: &'b [Block],
        location: Location,
    ) -> Result<Vec<&'b Paragraph>> {
        let mut out = Vec::new();
        for block in blocks {
            match block {
                Block::Paragraph(paragraph) => out.push(paragraph),
                Block::Table(table) => {
                    self.loss_once(Category::Tables, location, Reason::FlattenedToText)?;
                    for row in &table.rows {
                        for cell in &row.cells {
                            out.extend(self.cell_paragraphs(&cell.blocks, location)?);
                        }
                    }
                },
            }
        }
        Ok(out)
    }

    pub(super) fn header_table(
        &mut self,
        table: &Table,
        story: Story,
        location: Location,
    ) -> Result<HeaderFooterTable> {
        if table.rows.is_empty() {
            self.loss_once(Category::Tables, location, Reason::NotRepresentable)?;
            return Ok(HeaderFooterTable::default());
        }
        let mut grid = Grid::new(self, table, MAX_TABLE_COLUMNS);
        let empty = || HeaderFooterTableCell {
            blocks: vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                "",
            ))],
        };
        let mut rows = Vec::with_capacity(table.rows.len());
        for row in &table.rows {
            let mut cells = Vec::with_capacity(grid.columns());
            for cell in &row.cells {
                if cells.len() >= grid.columns() {
                    self.skipped_notes(&cell.blocks)?;
                    continue;
                }
                cells.push(HeaderFooterTableCell {
                    blocks: self.header_blocks(&cell.blocks, story, location)?,
                });
                let covered = (span(cell) - 1).min(grid.columns() - cells.len());
                cells.extend(std::iter::repeat_with(empty).take(covered));
            }
            cells.resize_with(grid.columns(), empty);
            let formatting = self.table_row(&mut grid, row);
            rows.push(HeaderFooterTableRow { cells, formatting });
        }
        Ok(HeaderFooterTable { rows })
    }
}
