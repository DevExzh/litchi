//! Formatting edits of a worksheet chart that keep the rest of its markup.

use litchi_drawingml::chart::edit::{self, AxisChange};

/// Format axes by their stable IDs; `None` when nothing changes.
///
/// # Errors
///
/// Returns an error for invalid axis settings, or when the result is not a
/// readable chart.
pub fn axes(
    xml: &[u8],
    changes: &[(u32, AxisChange)],
) -> litchi_drawingml::Result<Option<Vec<u8>>> {
    let updated = if let Some(updated) = edit::worksheet_axis_fields(xml, changes)? {
        // The plot reader validates these leaves. Other chart families can
        // require the full DrawingML reader.
        let plain = crate::edit::drawing_layout(&updated, &crate::objects::Limits::DEFAULT, false)
            .is_ok_and(|layout| layout.plot_properties().is_ok());
        if !plain {
            litchi_drawingml::chart::reader::read(
                updated.as_slice(),
                &litchi_drawingml::chart::Limits::DEFAULT,
            )?;
        }
        updated
    } else {
        edit::apply_worksheet_axis_changes(xml.to_vec(), changes)?
    };
    Ok((updated != xml).then_some(updated))
}
