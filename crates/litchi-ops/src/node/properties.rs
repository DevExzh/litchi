//! Property families outside the common metadata projection.

use litchi_core::Metadata;

use super::Value;
use crate::{File, Result};

#[derive(Default)]
pub(crate) struct Custom {
    pub(crate) skip: bool,
    pub(super) values: Vec<(String, Value<'static>)>,
    pub(crate) unsupported: Vec<String>,
}

pub(super) fn read(file: &File, data: &mut Metadata, custom: &mut Custom) -> Result<()> {
    match file {
        #[cfg(feature = "docx")]
        File::Docx(doc) => doc.read_properties(data, custom)?,
        #[cfg(feature = "xlsx")]
        File::Xlsx(book) => book.read_custom(custom)?,
        #[cfg(feature = "xlsb")]
        File::Xlsb(book) => book.read_custom(custom)?,
        #[cfg(feature = "pptx")]
        File::Pptx(deck) => deck.read_custom(custom)?,
        #[cfg(feature = "doc")]
        File::Doc(doc) => doc.read_properties(data, custom)?,
        #[cfg(feature = "xls")]
        File::Xls(book) => book.read_properties(data, custom)?,
        #[cfg(feature = "ppt")]
        File::Ppt(deck) => deck.read_properties(data, custom)?,
        _ => {
            let _ = (data, custom);
        },
    }
    Ok(())
}

#[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
pub(crate) fn ole(
    data: &mut Metadata,
    custom: &mut Custom,
    cfb: &litchi_cfb::SharedOleFile,
) -> Result<()> {
    let name = litchi_ole_common::property_set::Binding::DocumentSummaryInformation.name();
    if cfb.exists(&[name.as_str()]) {
        ole_fields(data, custom, &cfb.open_stream(&[name.as_str()])?)?;
    }
    Ok(())
}

#[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
pub(crate) fn ole_fields(data: &mut Metadata, custom: &mut Custom, bytes: &[u8]) -> Result<()> {
    use litchi_ole_common::property_set::{self as ps, Value as V, document_summary as doc};
    let stream = ps::Stream::parse(bytes)?;
    if let Some(summary) = stream.section(ps::DOCUMENT_SUMMARY_INFORMATION_FMTID) {
        let text = |id| match summary.property(id)? {
            V::Lpstr(s) | V::Lpwstr(s) => Some(s.clone()),
            _ => None,
        };
        data.language = text(doc::LANGUAGE);
        data.version = text(doc::DOCUMENT_VERSION);
        data.content_type = text(doc::CONTENT_TYPE);
        data.content_status = text(doc::CONTENT_STATUS);
    }
    if !custom.skip
        && let Some(section) = stream.section(ps::USER_DEFINED_PROPERTIES_FMTID)
    {
        for (name, value) in section.named_properties() {
            if name.starts_with('_') {
                continue;
            }
            let value = match value {
                V::Lpstr(s) | V::Lpwstr(s) => Value::from(s.clone()),
                V::I4(n) => Value::from(*n),
                V::R8(n) if n.is_finite() => Value::Number(*n),
                V::Bool(b) => Value::Bool(*b),
                _ => {
                    custom.unsupported.push(format!("custom.{name}"));
                    continue;
                },
            };
            custom.values.push((format!("custom.{name}"), value));
        }
    }
    Ok(())
}

#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
pub(crate) fn ooxml(custom: &mut Custom, props: &litchi_ooxml_common::custom::Props) {
    use litchi_ooxml_common::custom::Value as V;
    for (name, value) in props.iter() {
        let value = match value {
            V::Text(s) => Value::from(s.clone()),
            V::I32(n) => Value::from(*n),
            V::I64(n) => Value::from(*n),
            V::F32(n) => Value::Number((*n).into()),
            V::F64(n) => Value::Number(*n),
            V::Bool(b) => Value::Bool(*b),
            V::Time(_) | V::ExtendedTime(_) | V::Empty => {
                custom.unsupported.push(format!("custom.{name}"));
                continue;
            },
        };
        custom.values.push((format!("custom.{name}"), value));
    }
}
