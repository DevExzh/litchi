//! Shared `SpreadsheetML` worksheet-chart integration.

pub mod anchor;
pub mod builder;
mod codec;
pub mod format;
pub mod frames;
mod model;
mod pivot;
pub mod relationship;
pub mod replay;

pub use codec::{decode, read, write, write_with_external_data_id};

/// Whether a part is a classic or extended chart space.
pub fn is_chart(content_type: &str) -> bool {
    matches!(
        content_type,
        litchi_opc::constants::content_type::DML_CHART | "application/vnd.ms-office.chartex+xml"
    )
}

/// Test every chart formula, including series values, categories and titles.
/// The caller supplies the workbook-specific name binding context.
pub fn any_formula(xml: &[u8], used: impl Fn(&str) -> bool) -> crate::Result<bool> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut text = String::new();
    let mut inside = false;
    loop {
        match reader
            .read_event()
            .map_err(|e| crate::Error::Encoding(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == b"f" => {
                inside = true;
                text.clear();
            },
            Event::Text(e) if inside => text.push_str(
                &e.decode()
                    .map_err(|e| crate::Error::Encoding(e.to_string()))?,
            ),
            Event::CData(e) if inside => text.push_str(
                &e.decode()
                    .map_err(|e| crate::Error::Encoding(e.to_string()))?,
            ),
            Event::GeneralRef(e) if inside => {
                text.push_str(&litchi_ooxml_common::xml::decode_xml_reference(&e)?)
            },
            Event::End(e) if inside && e.local_name().as_ref() == b"f" => {
                if used(&text) {
                    return Ok(true);
                }
                inside = false;
            },
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests;
