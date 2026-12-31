//! Seed an empty, unselected worksheet from the BIFF8 writer.

use super::{Error, Result, WINDOW2_PAGED, WINDOW2_SELECTED, parse, window2_flags};

/// The source-independent template of an inserted empty worksheet.
pub(in crate::cell_values) struct Template {
    pub(in crate::cell_values) stream: Vec<u8>,
    pub(in crate::cell_values) origin: usize,
}

/// Prepare an empty worksheet substream from a freshly authored workbook.
///
/// The writer's single default worksheet is the template: its records are
/// exactly what the complete reader accepts for a new worksheet.  Its
/// `Window2` is deselected so the inserted tab never joins the selection.
pub(in crate::cell_values) fn empty_worksheet_template() -> Result<Template> {
    let mut builder = crate::writer::Builder::new();
    builder.add_worksheet("Sheet1")?;
    let template_error = |error: crate::package::Error| match error {
        crate::package::Error::Reader(error) => error,
        _ => Error::InvalidData("the empty worksheet template could not be authored".into()),
    };
    let package = builder.build().map_err(template_error)?;
    let bytes = package.to_bytes().map_err(template_error)?;
    let snapshot = crate::cell_values::Snapshot::from_bytes(
        bytes,
        litchi_ole_common::object::Limits::default(),
    )?;
    let workbook = snapshot.workbook_stream();
    let (_, tabs) = parse(workbook)?;
    let tab = tabs
        .first()
        .ok_or_else(|| Error::InvalidData("worksheet template has no tab".into()))?;
    let mut stream = Vec::new();
    stream
        .try_reserve_exact(tab.end - tab.start)
        .map_err(|_error| Error::Allocation("retaining the worksheet template"))?;
    stream.extend_from_slice(&workbook[tab.start..tab.end]);
    window2_flags(&mut stream, 0, WINDOW2_SELECTED | WINDOW2_PAGED)?;
    Ok(Template {
        stream,
        origin: tab.start,
    })
}
