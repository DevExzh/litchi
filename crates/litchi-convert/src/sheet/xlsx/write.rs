//! XLSX serialization through the typed `litchi-xlsx` authoring surface.

use litchi_core::FileFormat;

use crate::convert::write_limited;
use crate::error::{Error, Result};
use crate::report::Recorder;
use crate::sheet::model::Workbook;

pub(crate) fn write(
    workbook: &Workbook,
    pivots: litchi_xlsx::authoring::PivotParts,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let options = litchi_xlsx::authoring::Options::new()
        .macro_enabled(recorder.options().xlsm)
        .max_xml_attributes(recorder.options().limits.max_xml_attributes);
    write_limited(
        recorder.options(),
        |sink| litchi_xlsx::authoring::write_to_with_pivots(workbook, &options, pivots, sink),
        |error| Error::write(FileFormat::Xlsx, litchi_core::Error::from(error)),
    )
}
