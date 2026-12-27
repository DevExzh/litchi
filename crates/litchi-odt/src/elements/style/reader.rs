//! Style registry reader.

use super::{Element, Error, Result, Style, StyleRegistry};

impl StyleRegistry {
    /// Parse styles from XML content
    pub fn from_xml(xml_content: &str) -> Result<Self> {
        Self::read(xml_content, &mut Default::default())
    }

    pub(crate) fn read(
        xml_content: &str,
        pages: &mut crate::page_layout::geometry::Index,
    ) -> Result<Self> {
        use quick_xml::events::Event;
        let mut depth = 0usize;
        let mut registry = Self::default();

        // For now, use a simple approach that just parses style attributes
        // Full property parsing can be added later
        let mut reader = quick_xml::Reader::from_str(xml_content);

        loop {
            let at = reader.buffer_position() as usize;
            let event = reader.read_event();
            // Comments without markup cannot disguise a face. A nested
            // element, CDATA or a comment containing a tag can.
            if depth == 2
                && !matches!(event, Ok(Event::Empty(_) | Event::Text(_)))
                && !matches!(&event, Ok(Event::Comment(c)) if !c.contains(&b'<'))
            {
                pages.defaults.end_simple_faces(at);
            }
            match &event {
                Ok(Event::Start(e) | Event::Empty(e)) => {
                    pages.record(depth, e, xml_content);
                    depth += usize::from(matches!(event, Ok(Event::Start(_))));
                },
                Ok(Event::End(_)) => depth = depth.saturating_sub(1),
                _ => {},
            }
            match event {
                Ok(Event::Start(ref e)) => {
                    if e.name().as_ref() == b"style:style" {
                        let mut element = Element::try_new("style:style")?;

                        // Parse attributes
                        for attr_result in e.attributes() {
                            let attr = attr_result.map_err(|error| {
                                Error::XmlError(format!("invalid ODT style attribute: {error}"))
                            })?;
                            let key = std::str::from_utf8(attr.key.as_ref()).map_err(|error| {
                                Error::XmlError(format!(
                                    "invalid UTF-8 in ODT style attribute name: {error}"
                                ))
                            })?;
                            let value =
                                std::str::from_utf8(attr.value.as_ref()).map_err(|error| {
                                    Error::XmlError(format!(
                                        "invalid UTF-8 in ODT style attribute value: {error}"
                                    ))
                                })?;
                            element.try_set_attribute(
                                key,
                                value,
                                "ODT style registry attribute",
                            )?;
                        }

                        // Create style from element
                        registry.try_add_style(Style::from_element(element)?)?;
                    }
                },
                Ok(Event::Eof) => break,
                Err(error) => {
                    return Err(Error::XmlError(format!("invalid ODT style XML: {error}")));
                },
                _ => {},
            }
        }

        Ok(registry)
    }
}
