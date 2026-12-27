//! DOC tables as model tables.

use litchi_doc::Paragraph as DocParagraph;
use litchi_doc::parts::tap::{
    CellMergeStatus, TableJustification, TableProperties, TableWidth, TextDirection,
    VerticalAlignment, VerticalMergeStatus, WidthType,
};

use super::stories::Context;
use super::{Reader, props};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::{
    Block, Cell, CellMargins, CellProps, CellTextDirection, CellVerticalAlign, Row, RowHeight,
    RowProps, Table, TableAlignment, TableBorders, TableProps, VerticalMerge, Width,
};

/// One row of a table being rebuilt from its paragraphs.
struct RawRow<'p> {
    cells: Vec<Vec<&'p DocParagraph>>,
    properties: Option<&'p TableProperties>,
}

/// Splits the paragraphs of a table at `depth` into rows of cells. Deeper
/// paragraphs stay in the cell that contains them.
fn split_rows<'p>(
    paragraphs: impl IntoIterator<Item = &'p DocParagraph>,
    depth: u32,
) -> Vec<RawRow<'p>> {
    let mut rows = Vec::new();
    let mut cells = Vec::new();
    let mut cell = Vec::new();
    for paragraph in paragraphs {
        let properties = paragraph.properties();
        let paragraph_depth = properties.table_depth().max(1);
        if paragraph_depth > depth {
            cell.push(paragraph);
            continue;
        }
        let row_end = if depth == 1 {
            properties.is_table_row_end
        } else {
            properties.inner_table_row_end
        };
        if row_end {
            if !cell.is_empty() {
                cells.push(std::mem::take(&mut cell));
            }
            rows.push(RawRow {
                cells: std::mem::take(&mut cells),
                properties: properties.table_properties.as_ref(),
            });
            continue;
        }
        cell.push(paragraph);
        let cell_end = if depth == 1 {
            properties.is_table_cell_end
        } else {
            properties.inner_table_cell
        };
        if cell_end {
            cells.push(std::mem::take(&mut cell));
        }
    }
    if !cell.is_empty() {
        cells.push(cell);
    }
    if !cells.is_empty() {
        rows.push(RawRow {
            cells,
            properties: None,
        });
    }
    rows
}

impl Reader<'_, '_, '_> {
    /// Rebuilds a table, nested tables included, from its paragraphs.
    pub(super) fn table<'p>(
        &mut self,
        paragraphs: impl IntoIterator<Item = &'p DocParagraph>,
        depth: u32,
        context: Context,
    ) -> Result<Table> {
        let rows = split_rows(paragraphs, depth);
        let default_properties = TableProperties::default();
        // The grid is every distinct cell boundary of every row.
        let mut boundaries: Vec<i32> = Vec::new();
        for row in &rows {
            if let Some(properties) = row.properties {
                boundaries.extend(properties.cell_boundaries.iter().map(|b| i32::from(*b)));
            }
        }
        boundaries.sort_unstable();
        boundaries.dedup();
        let grid: Vec<i32> = boundaries
            .windows(2)
            .map(|pair| pair[1] - pair[0])
            .filter(|width| *width > 0)
            .collect();
        let props = rows
            .first()
            .map(|row| self.table_props(row.properties.unwrap_or(&default_properties)))
            .unwrap_or_default();
        // Only a line of the table can be switched off.
        let lined = props.borders != TableBorders::default();
        let mut model_rows = Vec::with_capacity(rows.len());
        for row in &rows {
            let properties = row.properties.unwrap_or(&default_properties);
            let mut model_cells: Vec<Cell> = Vec::with_capacity(row.cells.len());
            for (column, cell_paragraphs) in row.cells.iter().enumerate() {
                let cell_properties = properties
                    .cell_properties
                    .get(column)
                    .cloned()
                    .unwrap_or_default();
                let span = match (
                    properties.cell_boundaries.get(column),
                    properties.cell_boundaries.get(column + 1),
                ) {
                    (Some(left), Some(right)) => {
                        let left = boundaries.binary_search(&i32::from(*left)).unwrap_or(0);
                        let right = boundaries
                            .binary_search(&i32::from(*right))
                            .unwrap_or(left + 1);
                        u16::try_from(right.saturating_sub(left).max(1)).unwrap_or(1)
                    },
                    _ => 1,
                };
                if cell_properties.merge_status == CellMergeStatus::Merged
                    && let Some(previous) = model_cells.last_mut()
                {
                    previous.props.grid_span = previous.props.grid_span.saturating_add(span);
                    previous.props.borders.right =
                        cell_properties.borders.right.and_then(props::table_border);
                    if let (Some(width), Some(extra)) =
                        (previous.props.width, cell_width(properties, column))
                    {
                        previous.props.width = Some(width + extra);
                    }
                    continue;
                }
                let blocks = self.cell_blocks(cell_paragraphs, depth, context)?;
                model_cells.push(Cell {
                    props: cell_props(properties, column, &cell_properties, span, lined),
                    blocks,
                });
            }
            let height = properties.row_height.and_then(|height| {
                let value = height.unsigned_abs();
                match height {
                    0 => None,
                    1.. => Some(RowHeight::AtLeast(value)),
                    _ => Some(RowHeight::Exact(value)),
                }
            });
            model_rows.push(Row {
                props: RowProps {
                    height,
                    header: properties.is_header_row,
                    cant_split: !properties.allow_row_break,
                },
                cells: model_cells,
            });
        }
        self.recorder.converted(Category::Tables, 1);
        Ok(Table {
            props,
            grid,
            rows: model_rows,
        })
    }

    /// The blocks of one cell: its paragraphs, with each run of deeper
    /// paragraphs rebuilt as a nested table.
    fn cell_blocks(
        &mut self,
        paragraphs: &[&DocParagraph],
        depth: u32,
        context: Context,
    ) -> Result<Vec<Block>> {
        // Avoid spare full-sized blocks in single-paragraph cells. Nested
        // paragraphs can collapse into one table, so cap the initial size.
        let mut blocks = Vec::with_capacity(paragraphs.len().clamp(1, 4));
        let mut index = 0;
        while index < paragraphs.len() {
            let paragraph = paragraphs[index];
            if paragraph.properties().table_depth() > depth {
                let start = index;
                while index < paragraphs.len()
                    && paragraphs[index].properties().table_depth() > depth
                {
                    index += 1;
                }
                let nested = &paragraphs[start..index];
                if depth >= 15 {
                    self.recorder.degraded(
                        Category::Tables,
                        Location::Table { index: 0 },
                        Reason::FlattenedToText,
                    )?;
                    for paragraph in nested {
                        blocks.push(Block::Paragraph(self.paragraph(paragraph, context)?));
                    }
                } else {
                    blocks.push(Block::Table(self.table(
                        nested.iter().copied(),
                        depth + 1,
                        context,
                    )?));
                }
                continue;
            }
            blocks.push(Block::Paragraph(self.paragraph(paragraph, context)?));
            index += 1;
        }
        if blocks.is_empty() || matches!(blocks.last(), Some(Block::Table(_))) {
            blocks.push(Block::Paragraph(Default::default()));
        }
        Ok(blocks)
    }

    fn table_props(&self, properties: &TableProperties) -> TableProps {
        let border = |border: Option<litchi_doc::parts::tap::BorderStyle>| {
            border.and_then(props::table_border)
        };
        let gap = i32::from(properties.gap_half);
        TableProps {
            style: properties
                .table_style_index
                .and_then(|index| self.styles.get(&index).copied()),
            width: properties.preferred_width.and_then(width),
            alignment: Some(match properties.justification {
                TableJustification::Left => TableAlignment::Left,
                TableJustification::Center => TableAlignment::Center,
                TableJustification::Right => TableAlignment::Right,
            })
            .filter(|alignment| *alignment != TableAlignment::Left),
            indent: properties
                .cell_boundaries
                .first()
                .map(|left| i32::from(*left) + gap)
                .filter(|indent| *indent != 0)
                .or(match properties.preferred_indent {
                    Some(TableWidth {
                        value,
                        width_type: WidthType::Twips,
                    }) if value != 0 => Some(i32::from(value)),
                    _ => None,
                }),
            borders: TableBorders {
                top: border(properties.border_top),
                left: border(properties.border_left),
                bottom: border(properties.border_bottom),
                right: border(properties.border_right),
                inside_horizontal: border(properties.border_horizontal),
                inside_vertical: border(properties.border_vertical),
            },
            cell_margins: CellMargins {
                top: None,
                left: Some(gap.max(0)),
                bottom: None,
                right: Some(gap.max(0)),
            },
            cell_spacing: properties
                .cell_spacing
                .map(|spacing| i32::from(spacing.width))
                .filter(|spacing| *spacing > 0),
            fixed_layout: !properties.auto_fit,
            bidi_visual: properties.right_to_left,
            shading: None,
        }
    }
}

fn width(width: TableWidth) -> Option<Width> {
    match width.width_type {
        WidthType::Auto => Some(Width::Auto),
        WidthType::Twips => Some(Width::Twips(i32::from(width.value))),
        WidthType::Percentage => Some(Width::Percent(i32::from(width.value))),
    }
}

fn cell_width(properties: &TableProperties, column: usize) -> Option<i32> {
    let left = properties.cell_boundaries.get(column)?;
    let right = properties.cell_boundaries.get(column + 1)?;
    Some(i32::from(*right) - i32::from(*left))
}

fn cell_props(
    properties: &TableProperties,
    column: usize,
    cell: &litchi_doc::parts::tap::CellProperties,
    span: u16,
    lined: bool,
) -> CellProps {
    // A line that the cell states without having it is switched off.
    let border = |border: Option<litchi_doc::parts::tap::BorderStyle>, direct: bool| {
        border
            .and_then(props::table_border)
            .or((direct && lined).then_some(props::NO_BORDER))
    };
    let direct = cell.direct_style;
    CellProps {
        width: cell_width(properties, column),
        grid_span: span,
        vertical_merge: match cell.vertical_merge_status {
            VerticalMergeStatus::None => None,
            VerticalMergeStatus::First => Some(VerticalMerge::Restart),
            VerticalMergeStatus::Merged => Some(VerticalMerge::Continue),
        },
        borders: TableBorders {
            top: border(cell.borders.top, direct.border_top),
            left: border(cell.borders.left, direct.border_left),
            bottom: border(cell.borders.bottom, direct.border_bottom),
            right: border(cell.borders.right, direct.border_right),
            inside_horizontal: None,
            inside_vertical: None,
        },
        shading: cell
            .shading
            .map(props::cell_shading)
            .filter(|shading| shading.fill.is_some() || shading.pattern.0 != 0),
        vertical_align: match cell.vertical_alignment {
            VerticalAlignment::Top => None,
            VerticalAlignment::Center => Some(CellVerticalAlign::Center),
            VerticalAlignment::Bottom => Some(CellVerticalAlign::Bottom),
        },
        margins: CellMargins {
            top: cell.padding_top.map(i32::from),
            left: cell.padding_left.map(i32::from),
            bottom: cell.padding_bottom.map(i32::from),
            right: cell.padding_right.map(i32::from),
        },
        no_wrap: cell.no_wrap,
        fit_text: cell.fit_text,
        text_direction: match cell.text_direction {
            TextDirection::LrTb => None,
            TextDirection::TbRl => Some(CellTextDirection::TopToBottomRightToLeft),
            TextDirection::BtLr => Some(CellTextDirection::BottomToTopLeftToRight),
            TextDirection::LrBt => Some(CellTextDirection::LeftToRightTopToBottomRotated),
            TextDirection::TbLr => Some(CellTextDirection::TopToBottomLeftToRightRotated),
        },
    }
}
