//! Properties of RTF table rows and cells in the composition model.

use super::decoration::{border, cell_border, shading};
use crate::word::model::{
    CellMargins, CellTextDirection, Shading, TableAlignment, TableBorders, TableProps, Width,
};
use litchi_rtf::raw as r;
use litchi_rtf::table::{Cell, Row, TableEdgeDistances, TableSideDistance};
use r::{TableCellTextFlow, TableIndentUnit, TablePreferredWidthUnit, TableRowAlignment};

/// A distance in twips: that of `edge`, or of `inherited` if `edge` has none.
fn distance(edge: TableSideDistance, inherited: TableSideDistance) -> Option<i32> {
    let side = if edge.value.is_some() || edge.unit.is_some() {
        edge
    } else {
        inherited
    };
    match side.unit {
        Some(r::TableDistanceUnit::Null) => Some(0),
        _ => side.value.map(i32::from),
    }
}

/// The spacing between cells, if it is the same on every side.
fn spacing(distances: &TableEdgeDistances) -> Option<i32> {
    let none = TableSideDistance::default();
    let left = distance(distances.left, none)?;
    [distances.right, distances.top, distances.bottom]
        .into_iter()
        .all(|side| distance(side, none) == Some(left))
        .then_some(left)
}

/// The table properties an RTF row repeats.
pub(super) fn row(row: &Row<'_>, raw: &r::Tree<'_>) -> TableProps {
    let geometry = row.geometry();
    let line = |source: &Option<r::Border>| source.as_ref().and_then(|source| border(source, raw));
    let borders = row.borders();
    let shade = row.shading();
    // A row starts left of the text by its half gap.
    let edge = geometry
        .left_edge_twips()
        .map(|left| left + geometry.half_gap_twips().map_or(0, i32::from));
    TableProps {
        width: geometry.preferred_width().and_then(|width| {
            let value = width.value().map(i32::from);
            match width.unit() {
                TablePreferredWidthUnit::Twips => value.map(Width::Twips),
                TablePreferredWidthUnit::Percent => value.map(Width::Percent),
                TablePreferredWidthUnit::Null | TablePreferredWidthUnit::Auto => None,
            }
        }),
        alignment: row
            .layout()
            .alignment
            .and_then(|alignment| match alignment {
                TableRowAlignment::Left => None,
                TableRowAlignment::Center => Some(TableAlignment::Center),
                TableRowAlignment::Right => Some(TableAlignment::Right),
            }),
        indent: geometry
            .indent()
            .filter(|indent| indent.unit() == TableIndentUnit::Twips)
            .map(|indent| indent.value())
            .or(edge)
            .filter(|indent| *indent != 0),
        borders: TableBorders {
            top: line(&borders.top),
            left: line(&borders.left),
            bottom: line(&borders.bottom),
            right: line(&borders.right),
            inside_horizontal: line(&borders.horizontal),
            inside_vertical: line(&borders.vertical),
        },
        cell_spacing: spacing(row.spacing()).filter(|spacing| *spacing > 0),
        shading: shading(
            raw,
            shade.amount,
            shade.pattern,
            shade.foreground_color,
            shade.background_color,
        ),
        fixed_layout: !geometry.auto_fit(),
        ..TableProps::default()
    }
}

/// Whether `row` has a property [`row`] leaves out.
pub(super) fn has_unmapped(row: &Row<'_>, table: Option<r::TextDirection>) -> bool {
    let geometry = row.geometry();
    let shade = row.shading();
    (spacing(row.spacing()).is_none() && *row.spacing() != TableEdgeDistances::default())
        || *row.cell_defaults() != Default::default()
        || *row.positioning() != Default::default()
        || shade.raw_amount.is_some()
        || shade.raw_nil
        || shade.pattern_index.is_some()
        || row.banding() != Default::default()
        || row.autoformat_flags() != Default::default()
        || row.revision() != Default::default()
        || row.table_rsid().is_some()
        || row.layout().keep_with_following
        || geometry.leading_invisible_width().is_some()
        || geometry.trailing_invisible_width().is_some()
        || row
            .direction()
            .is_some_and(|direction| Some(direction) != table)
}

/// The margins of a cell. Word exchanges the left and top controls of a
/// cell's own margins, though not those of a row.
pub(super) fn cell_margins(row: &Row<'_>, cell: &Cell<'_>) -> CellMargins {
    let gap = row.geometry().half_gap_twips().map(i32::from);
    let (own, inherited) = (cell.padding(), row.padding());
    CellMargins {
        left: distance(own.top, inherited.left).or(gap),
        right: distance(own.right, inherited.right).or(gap),
        top: distance(own.left, inherited.top),
        bottom: distance(own.bottom, inherited.bottom),
    }
}

pub(super) fn cell_borders(row: &Row<'_>, cell: &Cell<'_>, raw: &r::Tree<'_>) -> TableBorders {
    // "No border" says something only if the table has borders.
    let over = *row.borders() != Default::default();
    let line = |source: &Option<r::Border>| {
        source.as_ref().and_then(|source| {
            if over {
                cell_border(source, raw)
            } else {
                border(source, raw)
            }
        })
    };
    let borders = cell.borders();
    TableBorders {
        top: line(&borders.top),
        left: line(&borders.left),
        bottom: line(&borders.bottom),
        right: line(&borders.right),
        ..TableBorders::default()
    }
}

pub(super) fn cell_shading(cell: &Cell<'_>, raw: &r::Tree<'_>) -> Option<Shading> {
    let shade = cell.shading();
    shading(
        raw,
        shade.amount,
        shade.pattern,
        shade.foreground_color,
        shade.background_color,
    )
}

pub(super) fn text_direction(flow: TableCellTextFlow) -> Option<CellTextDirection> {
    Some(match flow {
        TableCellTextFlow::LeftToRightTopToBottom => return None,
        TableCellTextFlow::RightToLeftTopToBottom => CellTextDirection::TopToBottomRightToLeft,
        TableCellTextFlow::LeftToRightBottomToTop => CellTextDirection::BottomToTopLeftToRight,
        TableCellTextFlow::LeftToRightTopToBottomVertical => {
            CellTextDirection::LeftToRightTopToBottomRotated
        },
        TableCellTextFlow::TopToBottomRightToLeftVertical => {
            CellTextDirection::TopToBottomRightToLeftRotated
        },
    })
}
