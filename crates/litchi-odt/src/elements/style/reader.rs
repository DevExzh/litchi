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
            let event = reader.read_event();
            match &event {
                Ok(Event::Start(e) | Event::Empty(e)) => {
                    if depth <= 3 {
                        let offset = e.as_ptr() as usize - xml_content.as_ptr() as usize - 1;
                        pages.record(depth, e.local_name().as_ref(), offset);
                    }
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
                Ok(quick_xml::events::Event::Eof) => break,
                Err(error) => {
                    return Err(Error::XmlError(format!("invalid ODT style XML: {error}")));
                },
                _ => {},
            }
        }

        Ok(registry)
    }
}
