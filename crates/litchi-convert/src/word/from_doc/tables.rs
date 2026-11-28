//! DOC tables as model tables.

use litchi_doc::parts::tap::{
    CellMergeStatus, TableJustification, TableProperties, TextDirection, VerticalAlignment,
    VerticalMergeStatus, WidthType,
};
use litchi_doc::table::Table as DocTable;

use super::stories::Context;
use super::{Reader, props, read_error};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::{
    Block, Cell, CellMargins, CellProps, CellTextDirection, CellVerticalAlign, Row, RowHeight,
    RowProps, Table, TableAlignment, TableBorders, TableProps, VerticalMerge, Width,
};

impl Reader<'_, '_, '_> {
    pub(super) fn table(&mut self, table: &DocTable, context: Context) -> Result<Table> {
        let table_index = self.model_table_counter();
        let rows = table.rows().map_err(read_error)?;
        // The grid is every distinct cell boundary of every row.
        let mut boundaries: Vec<i32> = Vec::new();
        for row in &rows {
            if let Some(properties) = row.properties() {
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
        let mut model_rows = Vec::with_capacity(rows.len());
        let mut nested_reported = false;
        let mut first_properties: Option<TableProperties> = None;
        for row in &rows {
            let properties = row.properties().cloned().unwrap_or_default();
            if first_properties.is_none() {
                first_properties = Some(properties.clone());
            }
            let cells = row.cells().map_err(read_error)?;
            let mut model_cells: Vec<Cell> = Vec::with_capacity(cells.len());
            for (column, cell) in cells.iter().enumerate() {
                let cell_properties = properties
                    .cell_properties
                    .get(column)
                    .cloned()
                    .or_else(|| cell.properties().cloned())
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
                    if let (Some(width), Some(extra)) =
                        (previous.props.width, cell_width(&properties, column))
                    {
                        previous.props.width = Some(width + extra);
                    }
                    continue;
                }
                let mut blocks = Vec::new();
                for paragraph in cell.paragraphs().map_err(read_error)? {
                    if paragraph.properties().table_depth() > 1 && !nested_reported {
                        nested_reported = true;
                        self.recorder.degraded(
                            Category::Tables,
                            Location::Table { index: table_index },
                            Reason::FlattenedToText,
                        )?;
                    }
                    blocks.push(Block::Paragraph(self.paragraph(&paragraph, context)?));
                }
                if blocks.is_empty() {
                    blocks.push(Block::Paragraph(Default::default()));
                }
                model_cells.push(Cell {
                    props: cell_props(&properties, column, &cell_properties, span),
                    blocks,
                });
            }
            let height = row.height().and_then(|height| {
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
                    header: row.is_header(),
                    cant_split: !properties.allow_row_break,
                },
                cells: model_cells,
            });
        }
        self.recorder.converted(Category::Tables, 1);
        let props = first_properties
            .map(|properties| self.table_props(&properties))
            .unwrap_or_default();
        Ok(Table {
            props,
            grid,
            rows: model_rows,
        })
    }

    fn model_table_counter(&mut self) -> usize {
        let counter = self
            .paragraph_counter
            .entry(crate::report::Story::TextBox)
            .or_insert(0);
        let index = *counter;
        *counter += 1;
        index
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
                .filter(|indent| *indent != 0),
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
                left: Some(gap).filter(|gap| *gap > 0),
                bottom: None,
                right: Some(gap).filter(|gap| *gap > 0),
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

fn width(width: litchi_doc::parts::tap::TableWidth) -> Option<Width> {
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
) -> CellProps {
    let border = |border: Option<litchi_doc::parts::tap::BorderStyle>| {
        border.and_then(props::table_border)
    };
    CellProps {
        width: cell_width(properties, column),
        grid_span: span,
        vertical_merge: match cell.vertical_merge_status {
            VerticalMergeStatus::None => None,
            VerticalMergeStatus::First => Some(VerticalMerge::Restart),
            VerticalMergeStatus::Merged => Some(VerticalMerge::Continue),
        },
        borders: TableBorders {
            top: border(cell.borders.top),
            left: border(cell.borders.left),
            bottom: border(cell.borders.bottom),
            right: border(cell.borders.right),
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
