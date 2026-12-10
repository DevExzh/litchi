//! XLSX serialization through the typed `litchi-xlsx` authoring surface.

use litchi_core::FileFormat;

use crate::convert::write_limited;
use crate::error::{Error, Result};
use crate::report::Recorder;
use crate::sheet::model::Workbook;

pub(crate) fn write(
    workbook: &Workbook,
    pivots: litchi_xlsx::authoring::PivotParts,
    mut objects: litchi_xlsx::authoring::ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    objects.set_macro_enabled(recorder.options().xlsm);
    let options = litchi_xlsx::authoring::Options::new()
        .max_xml_attributes(recorder.options().limits.max_xml_attributes);
    write_limited(
        recorder.options(),
        |sink| {
            litchi_xlsx::authoring::write_to_with_parts(workbook, &options, pivots, objects, sink)
        },
        |error| Error::write(FileFormat::Xlsx, litchi_core::Error::from(error)),
    )
}
