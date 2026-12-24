//! Two-stop linear gradients on DrawingML table cells.

use crate::opened::CellFill;
use litchi_drawingml::chart::edit::formatting::{Color, Fill};

/// Only project a gradient that can be described without losing a stop or transform.
pub(super) fn read(mut reader: quick_xml::reader::NsReader<&[u8]>) -> Option<CellFill> {
    reader.config_mut().expand_empty_elements = true;
    let mut stops = Vec::new();
    let Fill::Linear(colors, angle) = Fill::read_linear(
        &mut reader,
        Some((&mut stops, |color| match color {
            litchi_drawingml::color::Value::Rgb(c) => Some((Color::Rgb(*c), None)),
            litchi_drawingml::color::Value::Scheme(c) => Some((Color::Scheme(*c), None)),
            _ => None,
        })),
    )?
    else {
        return None;
    };
    if stops.as_slice() != [(0, None), (100_000, None)] {
        return None;
    }
    Some(CellFill::Linear(colors.try_into().ok()?, angle))
}
