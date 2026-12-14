//! Semantic SpreadsheetDrawing shape facade.
//!
//! XLSB worksheet streams point to the same standard `xdr` XML parts as XLSX;
//! their bounded grammar and semantic model are owned by the shared crate.

pub use litchi_spreadsheet_drawing::shape::{
    Anchor, AnchoredObject, Aspect, Autofit, Body, CellMarker, ClientData, Columns, ConnectionEnd,
    ConnectionShape, Coordinate32, Direction, EditAs, EditAsError, Emu, EmuExtent, EmuOffset,
    Geometry, Group, GroupTransform, Insets, Limits, NonVisual, Object, OleObject, Opaque,
    Paragraph, Preset, Properties, Run, Shape, Shapes, TextSize, Underline, Unknown,
    UnknownAttribute, UnknownElement, VerticalAnchor, Wrap, read, writer,
};

// A malformed run flag must not stop the editor from changing another field.
// Only retry an otherwise rejected drawing. Blank the offending attribute
// in a private copy so the shape decoder can validate the complete remainder
// under its original limits. The OPC payload and its byte offsets stay intact.
pub(crate) fn without_invalid_run_flags(xml: &str, limits: &Limits) -> Option<String> {
    use litchi_ooxml_common::xml::{attributes::BytesStartExt as _, is_drawingml_name};
    use quick_xml::{NsReader, XmlVersion, events::Event};
    let bytes = xml.as_bytes();
    if bytes.len() > limits.max_drawing_part_bytes {
        return None;
    }
    let mut reader = NsReader::from_reader(bytes);
    let mut depth = 0usize;
    let mut projection = None;
    loop {
        let (namespace, event) = reader.read_resolved_event().ok()?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                depth += usize::from(start);
                if depth > limits.max_xml_depth {
                    return None;
                }
                let local = tag.local_name();
                if !matches!(local.as_ref(), b"rPr" | b"defRPr" | b"endParaRPr")
                    || !is_drawingml_name(&namespace, tag.name(), local.as_ref())
                {
                    continue;
                }
                for attr in tag.checked_attributes() {
                    let attr = attr.ok()?;
                    if !matches!(attr.key.as_ref(), b"b" | b"i" | b"u") {
                        continue;
                    }
                    let value = attr
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                        .ok()?;
                    let valid = if attr.key.as_ref() == b"u" {
                        Underline::from_dml(&value).is_ok()
                    } else {
                        litchi_drawingml::text::parse_bool(&value).is_ok()
                    };
                    if valid {
                        continue;
                    }
                    let offset =
                        |slice: &[u8]| slice.as_ptr().addr().checked_sub(bytes.as_ptr().addr());
                    let begin = offset(attr.key.as_ref())?;
                    let raw = attr.value.as_ref();
                    let value_start = offset(raw)?;
                    let end = value_start.checked_add(raw.len())?;
                    let quote = bytes.get(value_start.checked_sub(1)?)?;
                    if !matches!(quote, b'\'' | b'"')
                        || bytes.get(end) != Some(quote)
                        || bytes.get(value_start..end) != Some(raw)
                        || bytes.get(begin) != attr.key.as_ref().first()
                    {
                        return None;
                    }
                    projection
                        .get_or_insert_with(|| bytes.to_vec())
                        .get_mut(begin..=end)?
                        .fill(b' ');
                }
            },
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Eof => return String::from_utf8(projection?).ok(),
            Event::DocType(_) => return None,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::GeneralRef(_) => {},
        }
    }
}
