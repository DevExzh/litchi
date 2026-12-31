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
use super::{ParagraphItem, Writer, paragraph_output_length, write_error};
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
            if matches!(blocks.first(), Some(Block::Table(t)) if !t.rows.is_empty()) {
                text.push('\r');
            }
            append_model_blocks(blocks, main, Form::DocCell, fields, text);
            if !matches!(blocks.last(), Some(Block::Paragraph(_))) {
                text.push('\r');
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
        let grid = Grid::new(self, table, MAX_TABLE_COLUMNS);
        let columns = grid.columns();
        let table_index = self
            .builder
            .add_table_in_flow(table.rows.len(), columns)
            .map_err(write_error)?;
        let root = litchi_doc::writer::Builder::table_path(table_index);
        self.table_rows(table, index, &root, grid, 0)?;
        // The paragraph the writer adds after each top-level table.
        self.cp += 1;
        Ok(())
    }

    fn table_rows(
        &mut self,
        table: &Table,
        index: usize,
        path: &litchi_doc::writer::TablePath,
        mut grid: Grid,
        depth: usize,
    ) -> Result<()> {
        let columns = grid.columns();
        let location = Location::Table { index };
        for (row_index, row) in table.rows.iter().enumerate() {
            let formatting = self.table_row(&mut grid, row);
            if let Err(error) = self
                .builder
                .set_table_path_row_formatting(path, row_index, formatting)
            {
                if depth != 0 {
                    return Err(write_error(error));
                }
                self.loss_once(Category::Tables, location, Reason::Approximated)?;
            }
            let mut column = 0;
            for cell in &row.cells {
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
                    self.skipped_notes(&cell.blocks)?;
                    continue;
                }
                // Keep the builder's opening paragraph when the cell starts
                // with a table. Its depth identifies the parent of the first row.
                let mut paragraphs = usize::from(
                    matches!(cell.blocks.first(), Some(Block::Table(t)) if !t.rows.is_empty()),
                );
                self.cp += paragraphs as u32;
                for block in &cell.blocks {
                    let paragraph = match block {
                        Block::Paragraph(p) => p,
                        Block::Table(child) => {
                            if depth == 8 {
                                for c in child.rows.iter().flat_map(|row| &row.cells) {
                                    self.skipped_notes(&c.blocks)?;
                                }
                                self.loss_once(
                                    Category::Tables,
                                    location,
                                    Reason::FlattenedToText,
                                )?;
                            } else if !child.rows.is_empty() {
                                let layout = Grid::new(self, child, MAX_TABLE_COLUMNS);
                                let nested = self
                                    .builder
                                    .add_nested_table_path_in_cell(
                                        path,
                                        row_index,
                                        column,
                                        child.rows.len(),
                                        layout.columns(),
                                    )
                                    .map_err(write_error)?;
                                self.builder
                                    .position_nested_table(&nested, paragraphs)
                                    .map_err(write_error)?;
                                self.table_rows(child, index, &nested, layout, depth + 1)?;
                            }
                            continue;
                        },
                    };
                    if paragraph.inlines.iter().any(|inline| {
                        matches!(inline, Inline::Picture(picture) if picture.floating.is_some())
                    }) {
                        self.recorder.degraded(
                            Category::Images,
                            Location::TableCell { table: index, row: row_index, column },
                            Reason::Approximated,
                        )?;
                    }
                    let (mut items, formatting) =
                        self.paragraph_items(paragraph, Story::Main, index, false)?;
                    // The final run also formats the cell mark. With a
                    // picture location on that mark Word draws another image.
                    if self.source == crate::FileFormat::Rtf
                        && matches!(items.last(), Some(ParagraphItem::Picture(..)))
                    {
                        items.push(ParagraphItem::Text(String::new(), Default::default()));
                    }
                    self.cp += paragraph_output_length(paragraph) + 1;
                    let result = if paragraphs == 0 {
                        self.builder.set_table_path_cell_paragraph_items(
                            path, row_index, column, items, formatting,
                        )
                    } else {
                        self.builder.append_table_path_cell_paragraph_items(
                            path, row_index, column, items, formatting,
                        )
                    };
                    result.map_err(write_error)?;
                    paragraphs += 1;
                }
                if !matches!(cell.blocks.last(), Some(Block::Paragraph(_))) {
                    self.cp += 1;
                }
                // Merged continuation cells hold one empty paragraph each.
                self.cp += u32::try_from(span(cell).saturating_sub(1)).unwrap_or(0);
                column += span(cell);
            }
            // Pad the row, then count the row-end mark.
            self.cp += u32::try_from(columns.saturating_sub(column) + 1).unwrap_or(0);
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
