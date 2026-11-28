//! XLSX serialization through the typed `litchi-xlsx` authoring surface.

use litchi_core::FileFormat;

use crate::error::{Error, Result};
use crate::report::Recorder;
use crate::sheet::model::Workbook;

pub(crate) fn write(workbook: &Workbook, recorder: &mut Recorder<'_>) -> Result<Vec<u8>> {
    let options = litchi_xlsx::authoring::Options::new()
        .max_xml_attributes(recorder.options().limits.max_xml_attributes);
    litchi_xlsx::authoring::write(workbook, &options)
        .map_err(|error| Error::write(FileFormat::Xlsx, litchi_core::Error::from(error)))
}
