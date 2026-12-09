//! Bind series labels to the header cells of a presentation's embedded chart workbook.

use std::io::Write as _;

use litchi_drawingml::chart::authoring::{Kind, Spec, column_name};
use quick_xml::{Reader, events::Event};

use super::tree::escape;
use crate::{Error, Result};

/// The shared chart writer stores a literal series title. When the host
/// supplies an editable worksheet, bind that title to its header and keep
/// the literal as the cached value.
pub(super) fn xml(spec: &Spec, workbook_rel: &str) -> Result<Vec<u8>> {
    let bytes = spec
        .to_xml(Some(workbook_rel))
        .map_err(|e| Error::Invalid(e.to_string()))?;
    let mut reader = Reader::from_reader(bytes.as_slice());
    let mut result = Vec::with_capacity(bytes.len());
    let mut copied = 0;
    let mut series_depth = None;
    let mut index = None;
    let mut depth = 0;
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(|e| Error::Xml(e.to_string()))? {
            Event::Start(element) if element.name().as_ref() == b"c:ser" => {
                depth += 1;
                series_depth = Some(depth);
                index = None;
            },
            Event::Empty(element)
                if Some(depth) == series_depth && element.name().as_ref() == b"c:idx" =>
            {
                index = element
                    .try_get_attribute("val")
                    .map_err(|e| Error::Xml(e.to_string()))?
                    .and_then(|a| std::str::from_utf8(&a.value).ok()?.parse::<usize>().ok());
            },
            Event::Start(element)
                if Some(depth) == series_depth && element.name().as_ref() == b"c:tx" =>
            {
                let i = index.ok_or(Error::Internal {
                    operation: "chart authoring",
                    reason: "series label has no index",
                })?;
                let name = &spec
                    .series()
                    .get(i)
                    .ok_or(Error::Internal {
                        operation: "chart authoring",
                        reason: "series index exceeds the authored data",
                    })?
                    .name;
                let col = match spec.variant().kind {
                    Kind::Scatter => 2 * i + 1,
                    Kind::Bubble => 3 * i + 1,
                    _ => i + 1,
                };
                reader
                    .read_to_end(element.name())
                    .map_err(|e| Error::Xml(e.to_string()))?;
                result.extend_from_slice(&bytes[copied..start]);
                write!(
                    result,
                    r#"<c:tx><c:strRef><c:f>Sheet1!${}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>"#,
                    column_name(col),
                    escape(name)
                )?;
                copied = reader.buffer_position() as usize;
            },
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                if Some(depth) == series_depth {
                    series_depth = None;
                }
                depth -= 1;
            },
            Event::Eof => break,
            _ => {},
        }
    }
    result.extend_from_slice(&bytes[copied..]);
    if result.len() > litchi_drawingml::chart::Limits::DEFAULT.max_output_bytes {
        return Err(Error::Invalid(
            "chart label caches exceed the chart part byte limit".into(),
        ));
    }
    Ok(result)
}
