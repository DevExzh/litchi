//! Extra namespace checks for shape identities, never for document reads.
//!
//! Ordinary readers retain quick-xml's lexical namespace matching. When
//! allocating or checking a patch, a declaration with a reference can also
//! bind a known identity element. Resolve it once at its declaring scope.

use crate::{Error, Result};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use quick_xml::reader::Reader;

/// A transfer with a referenced namespace must use the original raw path.
/// Proofs must reject an undecodable binding even when a shape does not use it.
pub(crate) fn referenced_declarations(xml: &[u8]) -> Result<bool> {
    if memchr::memchr(b'&', xml).is_none() {
        return Ok(false);
    }
    let mut reader = Reader::from_reader(xml);
    let mut found = false;
    loop {
        match reader.read_event()? {
            Event::Start(element) | Event::Empty(element) => {
                let raw = element.attributes_raw();
                if !raw.contains(&b'&') || memchr::memmem::find(raw, b"xmlns").is_none() {
                    continue;
                }
                for attribute in element.checked_attributes() {
                    let attribute = attribute.map_err(|e| Error::Xml(e.to_string()))?;
                    if attribute.key.as_namespace_binding().is_some()
                        && attribute.value.contains(&b'&')
                    {
                        litchi_opc::xml_namespace::decoded_uri(&attribute.value, reader.decoder())?;
                        found = true;
                    }
                }
            },
            Event::Eof => return Ok(found),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::namespace::NsReader;
    use quick_xml::name::Namespace;

    #[test]
    fn scoped_identity_bindings_decode_once_and_restore_the_parent() {
        let xml = br#"<s xmlns="urn:&#x61;" xmlns:q="urn:&#98;"><q:t/><n xmlns="urn:&#99;"><q:t xmlns:q="urn:&amp;#100;"/></n><q:t/></s>"#;
        let mut reader = NsReader::strict(xml.as_slice());
        for expected in [
            "urn:a",
            "urn:b",
            "urn:c",
            "urn:&#100;",
            "urn:c",
            "urn:b",
            "urn:a",
        ] {
            let event = reader.read_event().unwrap();
            let (name, _) = reader.resolver().resolve_event(event);
            assert_eq!(
                name,
                quick_xml::name::ResolveResult::Bound(Namespace(expected.as_bytes()))
            );
        }
    }

    #[test]
    fn only_namespace_attributes_select_the_original_transfer_path() {
        let text = br#"<s name="xmlns:q=&amp;"><!--xmlns:q='urn:&#65;'-->&amp;</s>"#;
        assert!(!referenced_declarations(text).unwrap());
        assert!(referenced_declarations(br#"<s xmlns="a&amp;b"/>"#).unwrap());
        assert!(matches!(
            referenced_declarations(br#"<s xmlns:q="&undefined;"/>"#),
            Err(Error::Xml(_))
        ));
    }
}
