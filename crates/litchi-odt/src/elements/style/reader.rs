//! Style registry reader.

use super::{Element, Error, Result, Style, StyleRegistry};

impl StyleRegistry {
    /// Parse styles from XML content
    pub fn from_xml(xml_content: &str) -> Result<Self> {
        let mut registry = Self::default();

        // For now, use a simple approach that just parses style attributes
        // Full property parsing can be added later
        let mut reader = quick_xml::Reader::from_str(xml_content);

        loop {
            match reader.read_event() {
                Ok(quick_xml::events::Event::Start(ref e)) => {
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
