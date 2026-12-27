//! The formatting in effect for the cells of a table: the table style chain,
//! the table's own properties, then the cell's.
//!
//! Targets that take borders, margins and shading on the cell itself write
//! what this module resolves.

use super::model::{CellMargins, CellProps, Document, StyleKind, TableProps};

/// Overlays `over` on `base`: every property `over` sets wins.
macro_rules! overlay {
    ($base:expr, $over:expr; $($field:ident),* $(,)?) => {
        $( if $over.$field.is_some() { $base.$field = $over.$field; } )*
    };
}

fn overlay_margins(base: &mut CellMargins, over: &CellMargins) {
    overlay!(base, over; top, left, bottom, right);
}

fn overlay_table(base: &mut TableProps, over: &TableProps) {
    overlay!(base, over; style, width, alignment, indent, cell_spacing, shading);
    base.borders = over.borders.over(base.borders);
    overlay_margins(&mut base.cell_margins, &over.cell_margins);
    base.fixed_layout |= over.fixed_layout;
    base.bidi_visual |= over.bidi_visual;
}

/// The table style `style` and its parents, root first. A table that names
/// no style takes the default one.
pub(super) fn style_chain(model: &Document, style: Option<usize>) -> Vec<usize> {
    let style = style.or_else(|| {
        model
            .styles
            .iter()
            .position(|style| style.kind == StyleKind::Table && style.is_default)
    });
    super::cascade::style_chain(&model.styles, style)
}

/// The sides of a cell that lie on the edge of its table.
#[cfg(any(feature = "odt", feature = "rtf"))]
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct Edges {
    pub(super) top: bool,
    pub(super) left: bool,
    pub(super) bottom: bool,
    pub(super) right: bool,
}

/// The table properties in effect.
pub(super) fn effective(model: &Document, table: &TableProps) -> TableProps {
    let mut props = TableProps::default();
    for index in style_chain(model, table.style) {
        if let Some(style) = &model.styles[index].table {
            overlay_table(&mut props, style);
        }
    }
    overlay_table(&mut props, table);
    props.style = table.style;
    props
}

/// The cell margins and shading in effect in a table of the effective
/// properties `table`.
pub(super) fn cell(table: &TableProps, cell: &CellProps) -> CellProps {
    let mut props = *cell;
    props.margins = table.cell_margins;
    overlay_margins(&mut props.margins, &cell.margins);
    props.shading = cell.shading.or(table.shading);
    props
}

/// The borders in effect on the four sides of a cell.
#[cfg(any(feature = "rtf", feature = "odt"))]
pub(super) fn cell_borders(
    table: &TableProps,
    cell: &CellProps,
    edges: Edges,
) -> super::model::TableBorders {
    table.borders.for_cell(
        cell.borders,
        [edges.top, edges.left, edges.bottom, edges.right],
    )
}
