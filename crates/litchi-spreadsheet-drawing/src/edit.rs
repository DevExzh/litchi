//! Drawings in eager XLSX and XLSB packages.

use litchi_opc::{OpcError, OpcPackage, PackURI};
use litchi_sheet::drawing::{Layout, Unsupported};

use crate::objects::{self, Change, Color, DrawingSource, Element, ElementKind, Limits};

/// Index drawing or chart markup with offsets into the original XML.
pub fn drawing_layout(xml: &[u8], limits: &Limits, read_text: bool) -> Result<Layout, Unsupported> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::XmlVersion;
    use quick_xml::events::Event;
    if xml.len() > limits.max_drawing_bytes {
        return Err(Unsupported);
    }
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut layout = Layout::default();
    loop {
        let start = origin.offset(reader.buffer_position()).ok_or(Unsupported)?;
        let event = reader.read_event().map_err(|_error| Unsupported)?;
        let end = origin.offset(reader.buffer_position()).ok_or(Unsupported)?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = std::str::from_utf8(tag.name().as_ref())
                    .map_err(|_error| Unsupported)?
                    .to_owned();
                let mut attrs = Vec::new();
                for attribute in tag.checked_attributes() {
                    let attribute = attribute.map_err(|_error| Unsupported)?;
                    let key = std::str::from_utf8(attribute.key.as_ref())
                        .map_err(|_error| Unsupported)?;
                    let value = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                        .map_err(|_error| Unsupported)?;
                    attrs.push((key.to_owned(), value.into_owned()));
                }
                layout.open(start..end, name, attrs, empty)?;
            },
            Event::End(_) => layout.close(start..end)?,
            Event::DocType(_) => return Err(Unsupported),
            Event::Eof => break,
            Event::Text(value) if read_text => layout.characters(
                &value
                    .xml_content(XmlVersion::Implicit1_0)
                    .map_err(|_error| Unsupported)?,
            ),
            Event::CData(value) if read_text => {
                layout.characters(&value.decode().map_err(|_error| Unsupported)?)
            },
            Event::GeneralRef(value) if read_text => layout.characters(
                &litchi_ooxml_common::xml::decode_xml_reference(&value)
                    .map_err(|_error| Unsupported)?,
            ),
            Event::Text(_)
            | Event::CData(_)
            | Event::GeneralRef(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_) => {},
        }
    }
    Ok(layout)
}

/// Read a worksheet's drawing, keeping the original bytes for deferred
/// effects only in hosts that support them. Package lookups report OPC
/// errors directly to the host, separately from drawing decoding errors.
pub fn eager_elements<C: Color, E: From<OpcError> + From<crate::Error>>(
    package: &OpcPackage,
    worksheet: &PackURI,
) -> Result<Vec<Element<C>>, E> {
    let Some(drawing) = objects::drawing_of(package.get_part(worksheet)?.rels())? else {
        return Ok(Vec::new());
    };
    let part = package.get_part(&drawing)?;
    let limits = Limits::from_source_limits(package.read_limits());
    let image = |target: &PackURI| {
        let image = package.get_part(target).ok()?;
        Some((image.content_type().to_owned(), image.blob().len() as u64))
    };
    if C::READ_EFFECTS {
        Ok(DrawingSource::Eager(part.blob_arc()).read(part.rels(), image, &limits)?)
    } else {
        Ok(objects::read(part.blob(), part.rels(), image, &limits)?)
    }
}

/// Each host owns staging, signed-package checks and undo history.
pub trait DrawingParts {
    type Error: From<crate::Error>;

    fn drawing_xml(&self, drawing: &PackURI) -> Result<(&[u8], Limits), Self::Error>;
    fn replace_drawing(&mut self, drawing: &PackURI, xml: Vec<u8>) -> Result<bool, Self::Error>;

    /// Count matching elements after appending, before staging the result.
    fn append(
        &mut self,
        drawing: &PackURI,
        fragment: &str,
        kind: ElementKind,
    ) -> Result<usize, Self::Error> {
        let (source, limits) = self.drawing_xml(drawing)?;
        let xml = objects::append(source, fragment, &limits)?;
        let count = objects::count(&xml, kind, &limits)?;
        self.replace_drawing(drawing, xml)?;
        Ok(count)
    }

    /// Stage a changed element, leaving the part untouched on a no-op.
    fn set(
        &mut self,
        drawing: &PackURI,
        kind: ElementKind,
        index: usize,
        change: &Change,
    ) -> Result<bool, Self::Error> {
        let (source, limits) = self.drawing_xml(drawing)?;
        match objects::change(source, kind, index, change, &limits)? {
            Some(xml) => self.replace_drawing(drawing, xml),
            None => Ok(false),
        }
    }
}
