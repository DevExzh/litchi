//! `PresentationML` namespace and relationship decoding helpers.

use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};
use litchi_ooxml_common::xml::unqualified_attribute_value;
pub(crate) use litchi_opc::xml_namespace::{
    NsReader, push_bindings as push_edit_bindings, push_read_bindings as push_bindings,
};
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, QName, ResolveResult};
use std::borrow::Cow;

use crate::{Error, Result};

pub(crate) const PRESENTATIONML_NAMESPACE: &[u8] =
    b"http://schemas.openxmlformats.org/presentationml/2006/main";
pub(crate) const STRICT_PRESENTATIONML_NAMESPACE: &[u8] =
    b"http://purl.oclc.org/ooxml/presentationml/main";

/// Return whether a resolved XML name belongs to `PresentationML`.
pub(crate) fn is_presentationml_name(
    namespace: &ResolveResult<'_>,
    name: QName<'_>,
    local_name: &[u8],
) -> bool {
    if name.local_name().as_ref() != local_name {
        return false;
    }
    match namespace {
        ResolveResult::Bound(Namespace(value)) => {
            *value == PRESENTATIONML_NAMESPACE || *value == STRICT_PRESENTATIONML_NAMESPACE
        },
        // A fragment can inherit the conventional prefix from its root while
        // quick-xml has not resolved that prefix in the local buffer.
        ResolveResult::Unknown(prefix) => prefix.as_slice() == b"p",
        ResolveResult::Unbound => false,
    }
}

/// Decode a relationship-namespace attribute from a resolved element.
pub(crate) fn relationship_attribute_value(
    element: &BytesStart<'_>,
    name: &[u8],
    decoder: Decoder,
    resolver: &NamespaceResolver,
) -> Result<Option<String>> {
    Ok(litchi_ooxml_common::relationships::attribute_value(
        element, name, decoder, resolver,
    )?)
}

/// Read the optional producer-visible `p:cSld@name` from a `PresentationML` part.
pub(crate) fn presentation_name(xml_bytes: &[u8]) -> Result<Option<String>> {
    let mut reader = NsReader::from_reader(xml_bytes);
    loop {
        let decoder = reader.decoder();
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        match event {
            Event::Start(element) | Event::Empty(element)
                if is_presentationml_name(&namespace, element.name(), b"cSld") =>
            {
                return Ok(Some(
                    unqualified_attribute_value(&element, b"name", decoder)?.unwrap_or_default(),
                ));
            },
            Event::Eof => return Ok(None),
            _ => {},
        }
    }
}

/// The shared fragment collector returns lexical bindings. Decode before
/// passing them to a resolver or escaping them into standalone XML.
pub(crate) fn inherited(xml: &[u8], start: usize, limits: &Limits) -> Result<InScopeNamespaces> {
    let scope = InScopeNamespaces::at_offset(xml, start, limits)?;
    if !scope.iter().any(|(_, value)| {
        value
            .iter()
            .any(|b| matches!(b, b'&' | b'\r' | b'\n' | b'\t'))
    }) {
        return Ok(scope);
    }
    let decoder = quick_xml::Reader::from_reader(xml).decoder();
    let mut bindings = Vec::with_capacity(scope.len());
    for (prefix, value) in scope.iter() {
        bindings.push((
            prefix.into(),
            litchi_opc::xml_namespace::read_uri(value, decoder)
                .into_owned()
                .into_boxed_slice(),
        ));
    }
    Ok(InScopeNamespaces::from_declarations(bindings))
}

pub(crate) fn self_contained_fragment<'a>(
    xml: &'a [u8],
    start: usize,
    len: usize,
    limits: &Limits,
) -> Result<Cow<'a, [u8]>> {
    let fragment = xml
        .get(start..)
        .and_then(|tail| tail.get(..len))
        .filter(|b| b.first() == Some(&b'<'))
        .ok_or_else(|| Error::Invalid("invalid XML fragment range".into()))?;
    Ok(inherited(xml, start, limits)?.make_self_contained(fragment, limits)?)
}
