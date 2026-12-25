//! Tables of the DOC target: body, nested, and header or footer tables.

use litchi_doc::parts::tap::{
    BorderStyle as TapBorder, CellBorders, CellShading, VerticalAlignment, VerticalMergeStatus,
};
use litchi_doc::writer::{
    HeaderFooterBlock, HeaderFooterParagraph, HeaderFooterTable, HeaderFooterTableCell,
    HeaderFooterTableRow,
};

use super::{
    MAX_ROW_PROPERTY_BYTES, MAX_TABLE_COLUMNS, Writer, border_type, paragraph_output_length,
    pattern, write_error,
};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Story};
use crate::word::model::{Block, Border, Inline, Paragraph, Shading, Table, VerticalMerge};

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

impl Writer<'_, '_, '_> {
    pub(super) fn table(&mut self, table: &Table, index: usize) -> Result<()> {
        let location = Location::Table { index };
        let columns: usize = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(1)
            .clamp(1, 63);
        if table.rows.is_empty() {
            return Ok(());
        }
        if columns > MAX_TABLE_COLUMNS {
            // A row this wide does not fit one PAPX page of the DOC writer:
            // keep its cell text as paragraphs.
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
        let table_index = self
            .builder
            .add_table_in_flow(table.rows.len(), columns)
            .map_err(write_error)?;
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
        let mut header_prefix = true;
        let mut merging = vec![false; columns];
        for (row_index, row) in table.rows.iter().enumerate() {
            let mut formatting = litchi_doc::writer::TableRow::default();
            header_prefix &= row.props.header;
            formatting.is_header = header_prefix;
            formatting.allow_break = !row.props.cant_split;
            formatting.height = match row.props.height {
                Some(crate::word::model::RowHeight::AtLeast(value)) => {
                    i16::try_from(value).unwrap_or(i16::MAX)
                },
                Some(crate::word::model::RowHeight::Exact(value)) => {
                    -i16::try_from(value).unwrap_or(i16::MAX)
                },
                None => 0,
            };
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                for part in 0..span {
                    if column >= columns {
                        break;
                    }
                    let mut doc_cell = litchi_doc::writer::TableCell {
                        width: widths[column],
                        merged: part > 0,
                        ..Default::default()
                    };
                    doc_cell.vertical_merge = match cell.props.vertical_merge {
                        Some(VerticalMerge::Restart) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        Some(VerticalMerge::Continue) if merging[column] => {
                            VerticalMergeStatus::Merged
                        },
                        Some(VerticalMerge::Continue) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        None => {
                            merging[column] = false;
                            VerticalMergeStatus::None
                        },
                    };
                    if part == 0 {
                        doc_cell.vertical_alignment = match cell.props.vertical_align {
                            Some(crate::word::model::CellVerticalAlign::Center) => {
                                VerticalAlignment::Center
                            },
                            Some(crate::word::model::CellVerticalAlign::Bottom) => {
                                VerticalAlignment::Bottom
                            },
                            _ => VerticalAlignment::Top,
                        };
                        let borders = &cell.props.borders;
                        let fallback = &table.props.borders;
                        doc_cell.borders = CellBorders {
                            top: borders.top.or(fallback.top).map(tap_border),
                            left: borders.left.or(fallback.left).map(tap_border),
                            bottom: borders.bottom.or(fallback.bottom).map(tap_border),
                            right: borders.right.or(fallback.right).map(tap_border),
                            diagonal_down: None,
                            diagonal_up: None,
                        };
                        doc_cell.shading = cell.props.shading.map(cell_shading);
                        doc_cell.no_wrap = cell.props.no_wrap;
                        doc_cell.fit_text = cell.props.fit_text;
                    }
                    formatting.cells.push(doc_cell);
                    column += 1;
                }
            }
            while formatting.cells.len() < columns {
                merging[formatting.cells.len()] = false;
                formatting.cells.push(litchi_doc::writer::TableCell {
                    width: widths[formatting.cells.len()],
                    ..Default::default()
                });
            }
            let row_bytes = formatting.encoded_len().unwrap_or(usize::MAX);
            if row_bytes > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.borders = CellBorders::default();
                }
                self.loss_once(
                    Category::Tables,
                    location,
                    Reason::ExceedsTargetLimit {
                        limit: crate::report::TargetLimit::RecordSize,
                        value: row_bytes as u64,
                        maximum: MAX_ROW_PROPERTY_BYTES as u64,
                    },
                )?;
            }
            if formatting.encoded_len().unwrap_or(usize::MAX) > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.shading = None;
                    cell.padding_top = None;
                    cell.padding_left = None;
                    cell.padding_bottom = None;
                    cell.padding_right = None;
                }
            }
            if self
                .builder
                .set_table_row_formatting(table_index, row_index, formatting)
                .is_err()
            {
                self.loss_once(Category::Tables, location, Reason::Approximated)?;
            }
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                if column >= columns {
                    self.loss_once(
                        Category::Tables,
                        location,
                        Reason::ExceedsTargetLimit {
                            limit: crate::report::TargetLimit::TableColumns,
                            value: columns as u64 + 1,
                            maximum: 63,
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
            self.loss_once(Category::Tables, location, Reason::FlattenedToText)?;
            return Ok(());
        }
        let columns = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(1)
            .clamp(1, MAX_TABLE_COLUMNS);
        if table.rows.is_empty() {
            return Ok(());
        }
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
        let mut prepared = Vec::with_capacity(table.rows.len());
        for (row_index, row) in table.rows.iter().enumerate() {
            let height = match row.props.height {
                Some(crate::word::model::RowHeight::AtLeast(value)) => {
                    i16::try_from(value).unwrap_or(i16::MAX)
                },
                Some(crate::word::model::RowHeight::Exact(value)) => {
                    -i16::try_from(value).unwrap_or(i16::MAX)
                },
                None => 0,
            };
            let mut formatting = litchi_doc::writer::TableRow {
                is_header: row.props.header,
                allow_break: !row.props.cant_split,
                height,
                ..Default::default()
            };
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                for part in 0..span {
                    if column >= columns {
                        break;
                    }
                    let mut doc_cell = litchi_doc::writer::TableCell {
                        width: widths[column],
                        merged: part > 0,
                        ..Default::default()
                    };
                    if part == 0 {
                        doc_cell.vertical_merge = match cell.props.vertical_merge {
                            Some(VerticalMerge::Restart) => VerticalMergeStatus::First,
                            Some(VerticalMerge::Continue) => VerticalMergeStatus::Merged,
                            None => VerticalMergeStatus::None,
                        };
                        let fallback = &table.props.borders;
                        doc_cell.borders = CellBorders {
                            top: cell.props.borders.top.or(fallback.top).map(tap_border),
                            left: cell.props.borders.left.or(fallback.left).map(tap_border),
                            bottom: cell
                                .props
                                .borders
                                .bottom
                                .or(fallback.bottom)
                                .map(tap_border),
                            right: cell.props.borders.right.or(fallback.right).map(tap_border),
                            diagonal_down: None,
                            diagonal_up: None,
                        };
                        doc_cell.shading = cell.props.shading.map(cell_shading);
                        doc_cell.no_wrap = cell.props.no_wrap;
                        doc_cell.fit_text = cell.props.fit_text;
                    }
                    formatting.cells.push(doc_cell);
                    column += 1;
                }
            }
            while formatting.cells.len() < columns {
                formatting.cells.push(litchi_doc::writer::TableCell {
                    width: widths[formatting.cells.len()],
                    ..Default::default()
                });
            }
            let row_formatting = formatting;
            let mut prepared_cells = Vec::new();
            column = 0;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                if column >= columns {
                    break;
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
        let columns: usize = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(1)
            .clamp(1, 63);
        if table.rows.is_empty() {
            self.loss_once(Category::Tables, location, Reason::NotRepresentable)?;
            return Ok(HeaderFooterTable::default());
        }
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
        let mut header_prefix = true;
        let mut merging = vec![false; columns];
        let mut rows = Vec::with_capacity(table.rows.len());
        for (row_index, row) in table.rows.iter().enumerate() {
            let mut formatting = litchi_doc::writer::TableRow::default();
            header_prefix &= row.props.header;
            formatting.is_header = header_prefix;
            formatting.allow_break = !row.props.cant_split;
            formatting.height = match row.props.height {
                Some(crate::word::model::RowHeight::AtLeast(value)) => {
                    i16::try_from(value).unwrap_or(i16::MAX)
                },
                Some(crate::word::model::RowHeight::Exact(value)) => {
                    -i16::try_from(value).unwrap_or(i16::MAX)
                },
                None => 0,
            };
            let mut cells = Vec::new();
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                for part in 0..span {
                    if column >= columns {
                        break;
                    }
                    let mut doc_cell = litchi_doc::writer::TableCell {
                        width: widths[column],
                        merged: part > 0,
                        ..Default::default()
                    };
                    doc_cell.vertical_merge = match cell.props.vertical_merge {
                        Some(VerticalMerge::Restart) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        Some(VerticalMerge::Continue) if merging[column] => {
                            VerticalMergeStatus::Merged
                        },
                        Some(VerticalMerge::Continue) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        None => {
                            merging[column] = false;
                            VerticalMergeStatus::None
                        },
                    };
                    let blocks = if part == 0 {
                        self.header_blocks(&cell.blocks, story, location)?
                    } else {
                        vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                            "",
                        ))]
                    };
                    if part == 0 {
                        doc_cell.vertical_alignment = match cell.props.vertical_align {
                            Some(crate::word::model::CellVerticalAlign::Center) => {
                                VerticalAlignment::Center
                            },
                            Some(crate::word::model::CellVerticalAlign::Bottom) => {
                                VerticalAlignment::Bottom
                            },
                            _ => VerticalAlignment::Top,
                        };
                        let borders = &cell.props.borders;
                        let fallback = &table.props.borders;
                        doc_cell.borders = CellBorders {
                            top: borders.top.or(fallback.top).map(tap_border),
                            left: borders.left.or(fallback.left).map(tap_border),
                            bottom: borders.bottom.or(fallback.bottom).map(tap_border),
                            right: borders.right.or(fallback.right).map(tap_border),
                            diagonal_down: None,
                            diagonal_up: None,
                        };
                        doc_cell.shading = cell.props.shading.map(cell_shading);
                        doc_cell.no_wrap = cell.props.no_wrap;
                        doc_cell.fit_text = cell.props.fit_text;
                        doc_cell.padding_top = cell
                            .props
                            .margins
                            .top
                            .and_then(|value| u16::try_from(value).ok());
                        doc_cell.padding_left = cell
                            .props
                            .margins
                            .left
                            .and_then(|value| u16::try_from(value).ok());
                        doc_cell.padding_bottom = cell
                            .props
                            .margins
                            .bottom
                            .and_then(|value| u16::try_from(value).ok());
                        doc_cell.padding_right = cell
                            .props
                            .margins
                            .right
                            .and_then(|value| u16::try_from(value).ok());
                    }
                    formatting.cells.push(doc_cell);
                    cells.push(HeaderFooterTableCell { blocks });
                    column += 1;
                }
            }
            while formatting.cells.len() < columns {
                merging[formatting.cells.len()] = false;
                formatting.cells.push(litchi_doc::writer::TableCell {
                    width: widths[formatting.cells.len()],
                    ..Default::default()
                });
                cells.push(HeaderFooterTableCell {
                    blocks: vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                        "",
                    ))],
                });
            }
            let row_bytes = formatting.encoded_len().unwrap_or(usize::MAX);
            if row_bytes > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.borders = CellBorders::default();
                }
                self.loss_once(
                    Category::Tables,
                    location,
                    Reason::ExceedsTargetLimit {
                        limit: crate::report::TargetLimit::RecordSize,
                        value: row_bytes as u64,
                        maximum: MAX_ROW_PROPERTY_BYTES as u64,
                    },
                )?;
            }
            if formatting.encoded_len().unwrap_or(usize::MAX) > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.shading = None;
                    cell.padding_top = None;
                    cell.padding_left = None;
                    cell.padding_bottom = None;
                    cell.padding_right = None;
                }
            }
            rows.push(HeaderFooterTableRow { cells, formatting });
            let _ = row_index;
        }
        Ok(HeaderFooterTable { rows })
    }
}
