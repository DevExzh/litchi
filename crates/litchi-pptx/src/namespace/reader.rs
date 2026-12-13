//! Extra namespace checks for shape identities, never for document reads.
//!
//! Ordinary readers retain quick-xml's lexical namespace matching. When
//! allocating or checking a patch, a declaration with a reference can also
//! bind a known identity element. Resolve it once at its declaring scope.

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::XmlVersion;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver};
use quick_xml::reader::{NsReader, Reader};

use crate::{Error, Result};

/// Read a shape identity or insertion boundary without changing source spans.
/// Only shadow declarations that actually contain references. The lexical
/// resolver already checked the declaration count and pops both bindings
/// together at the end of the scope.
pub(crate) fn identity_event<'a>(reader: &mut NsReader<&'a [u8]>) -> Result<Event<'a>> {
    let event = reader.read_event()?;
    if let Event::Start(element) | Event::Empty(element) = &event {
        let decoder = reader.decoder();
        declarations(element, decoder, Some(reader.resolver_mut()))?;
    }
    Ok(event)
}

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
                found |= declarations(&element, reader.decoder(), None)?;
            },
            Event::Eof => return Ok(found),
            _ => {},
        }
    }
}

fn declarations(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    mut resolver: Option<&mut NamespaceResolver>,
) -> Result<bool> {
    let raw = element.attributes_raw();
    if memchr::memchr(b'&', raw).is_none() || memchr::memmem::find(raw, b"xmlns").is_none() {
        return Ok(false);
    }
    let mut found = false;
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|e| Error::Xml(e.to_string()))?;
        if let Some(prefix) = attribute.key.as_namespace_binding()
            && attribute.value.contains(&b'&')
        {
            let uri = attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)?;
            if let Some(scope) = resolver.as_mut() {
                scope
                    .add(prefix, Namespace(uri.as_bytes()))
                    .map_err(|e| Error::Xml(e.to_string()))?;
            }
            found = true;
        }
    }
    Ok(found)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn scoped_identity_bindings_decode_once_and_restore_the_parent() {
        let xml = br#"<s xmlns="urn:&#x61;" xmlns:q="urn:&#98;"><q:t/><n xmlns="urn:&#99;"><q:t xmlns:q="urn:&amp;#100;"/></n><q:t/></s>"#;
        let mut reader = NsReader::from_reader(xml.as_slice());
        for expected in [
            "urn:a",
            "urn:b",
            "urn:c",
            "urn:&#100;",
            "urn:c",
            "urn:b",
            "urn:a",
        ] {
            let event = identity_event(&mut reader).unwrap();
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
