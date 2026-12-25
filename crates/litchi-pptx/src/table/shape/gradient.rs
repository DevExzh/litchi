//! Two-stop linear gradients on DrawingML table cells.

use crate::opened::CellFill;
use litchi_drawingml::chart::edit::formatting::Fill;

/// Only project a gradient that can be described without losing a stop or transform,
/// and its common opacity.
pub(super) fn read(
    mut reader: quick_xml::reader::NsReader<&[u8]>,
) -> Option<(CellFill, Option<u32>)> {
    reader.config_mut().expand_empty_elements = true;
    let mut stops = Vec::new();
    let Fill::Linear(colors, angle) = Fill::read_linear(
        &mut reader,
        Some((&mut stops, litchi_drawingml::fill::direct::plain_color)),
    )?
    else {
        return None;
    };
    let [(0, first), (100_000, last)] = stops.as_slice() else {
        return None;
    };
    if first != last {
        return None;
    }
    Some((CellFill::Linear(colors.try_into().ok()?, angle), *first))
}
