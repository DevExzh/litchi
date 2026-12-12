//! Resolve XML namespace bindings once, at the scope that declares them.
//!
//! quick-xml's namespace stack stores the lexical attribute bytes. XML name
//! comparisons need the normalized value instead. Keep the token stream and
//! all offsets in the original byte domain, including when a binding shrinks.

use std::borrow::Cow;
use std::io::BufRead;
use std::ops::Deref;

use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::encoding::Decoder;
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceError, NamespaceResolver, QName, ResolveResult};
use quick_xml::reader::{Config, Reader};
use quick_xml::{Result, XmlVersion};

/// Decode one lexical declaration exactly once. In particular an escaped
/// ampersand followed by reference-like text stays literal.
pub(crate) fn decoded_uri(value: &[u8], decoder: Decoder) -> Result<Cow<'_, str>> {
    Attribute {
        key: QName(b"xmlns"),
        value: Cow::Borrowed(value),
    }
    .decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
}

#[inline]
pub(crate) fn push_bindings(
    resolver: &mut NamespaceResolver,
    element: &BytesStart<'_>,
    decoder: Decoder,
) -> Result<()> {
    let depth = resolver.level().checked_add(1).ok_or_else(|| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidData,
            "XML namespace depth overflow",
        )
    })?;
    let raw = element.attributes_raw();
    if raw.len() < b"xmlns=\"\"".len() || !raw.windows(5).any(|s| s == b"xmlns") {
        resolver.set_level(depth);
        return Ok(());
    }
    // The stock resolver is sufficient when lexical and normalized
    // attribute values are identical. Keep its malformed-attribute and
    // declaration limit behavior on ordinary start tags.
    if !needs_decoding(raw) {
        return Ok(resolver.push(element)?);
    }
    resolver.set_level(depth);
    declarations(resolver, element, decoder)
}

fn needs_decoding(bytes: &[u8]) -> bool {
    bytes
        .iter()
        .any(|b| matches!(b, b'&' | b'\r' | b'\n' | b'\t'))
}

fn declarations(
    resolver: &mut NamespaceResolver,
    element: &BytesStart<'_>,
    decoder: Decoder,
) -> Result<()> {
    let maximum = resolver.max_declarations_per_element();
    let mut count = 0;
    for attribute in element.checked_attributes() {
        let attribute = attribute?;
        if let Some(prefix) = attribute.key.as_namespace_binding() {
            if count >= maximum {
                return Err(NamespaceError::TooManyDeclarations(maximum).into());
            }
            let value = decoded_uri(&attribute.value, decoder)?;
            resolver.add(prefix, Namespace(value.as_bytes()))?;
            count += 1;
        }
    }
    Ok(())
}

/// Both slice and buffered readers use the same resolver. Empty and end tags
/// retain their bindings until the caller has finished inspecting the event.
pub(crate) struct NsReader<R> {
    reader: Reader<R>,
    resolver: NamespaceResolver,
    pending_pop: bool,
}

impl<R> NsReader<R> {
    pub(crate) fn from_reader(source: R) -> Self {
        Self::new(Reader::from_reader(source))
    }

    fn new(reader: Reader<R>) -> Self {
        Self {
            reader,
            resolver: NamespaceResolver::default(),
            pending_pop: false,
        }
    }

    pub(crate) fn config_mut(&mut self) -> &mut Config {
        self.reader.config_mut()
    }

    #[inline]
    pub(crate) fn resolver(&self) -> &NamespaceResolver {
        &self.resolver
    }

    pub(crate) fn resolver_mut(&mut self) -> &mut NamespaceResolver {
        &mut self.resolver
    }

    #[inline]
    fn observe(&mut self, event: &Event<'_>) -> Result<()> {
        if self.pending_pop {
            self.resolver.pop();
        }
        self.pending_pop = matches!(event, Event::End(_) | Event::Empty(_));
        if let Event::Start(element) | Event::Empty(element) = event {
            push_bindings(&mut self.resolver, element, self.reader.decoder())?;
        }
        Ok(())
    }
}

impl<R> Deref for NsReader<R> {
    type Target = Reader<R>;
    fn deref(&self) -> &Self::Target {
        &self.reader
    }
}

impl<'a> NsReader<&'a [u8]> {
    pub(crate) fn from_str(xml: &'a str) -> Self {
        Self::new(Reader::from_str(xml))
    }

    #[inline]
    pub(crate) fn read_event(&mut self) -> Result<Event<'a>> {
        let event = self.reader.read_event()?;
        self.observe(&event)?;
        Ok(event)
    }

    #[inline]
    pub(crate) fn read_resolved_event(&mut self) -> Result<(ResolveResult<'_>, Event<'a>)> {
        let event = self.read_event()?;
        Ok(self.resolver.resolve_event(event))
    }

    pub(crate) fn read_to_end(&mut self, end: QName<'_>) -> Result<()> {
        self.reader.read_to_end(end)?;
        self.resolver.pop();
        Ok(())
    }
}

impl<R: BufRead> NsReader<R> {
    pub(crate) fn read_event_into<'a>(&mut self, buffer: &'a mut Vec<u8>) -> Result<Event<'a>> {
        let event = self.reader.read_event_into(buffer)?;
        self.observe(&event)?;
        Ok(event)
    }

    pub(crate) fn read_resolved_event_into<'a>(
        &mut self,
        buffer: &'a mut Vec<u8>,
    ) -> Result<(ResolveResult<'_>, Event<'a>)> {
        let event = self.read_event_into(buffer)?;
        Ok(self.resolver.resolve_event(event))
    }
}

/// The shared fragment collector returns lexical bindings. Decode before
/// passing them to a resolver or escaping them into standalone XML.
pub(crate) fn inherited(
    xml: &[u8],
    start: usize,
    limits: &Limits,
) -> crate::Result<InScopeNamespaces> {
    let scope = InScopeNamespaces::at_offset(xml, start, limits)?;
    if !scope.iter().any(|(_, value)| needs_decoding(value)) {
        return Ok(scope);
    }
    let decoder = Reader::from_reader(xml).decoder();
    let mut bindings = Vec::with_capacity(scope.len());
    for (prefix, value) in scope.iter() {
        bindings.push((
            prefix.into(),
            decoded_uri(value, decoder)?.as_bytes().into(),
        ));
    }
    Ok(InScopeNamespaces::from_declarations(bindings))
}

pub(crate) fn self_contained_fragment<'a>(
    xml: &'a [u8],
    start: usize,
    len: usize,
    limits: &Limits,
) -> crate::Result<Cow<'a, [u8]>> {
    let fragment = xml
        .get(start..)
        .and_then(|tail| tail.get(..len))
        .filter(|b| b.first() == Some(&b'<'))
        .ok_or_else(|| crate::Error::Invalid("invalid XML fragment range".into()))?;
    Ok(inherited(xml, start, limits)?.make_self_contained(fragment, limits)?)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decoded_scope_tracks_shadowing_empty_and_end_events_in_both_readers() {
        let xml = br#"<r xmlns="urn:&#x61;" xmlns:q="urn:&#98;"><q:a q:name="v"/><n xmlns="urn:&#99;"><q:b xmlns:q="urn:&amp;#100;"/></n><z/></r>"#;
        let mut slice = NsReader::from_reader(xml.as_slice());
        let mut buffered = NsReader::from_reader(std::io::Cursor::new(xml));
        let mut buf = Vec::new();
        for expected in [
            "urn:a",
            "urn:b",
            "urn:c",
            "urn:&#100;",
            "urn:c",
            "urn:a",
            "urn:a",
        ] {
            buf.clear();
            let (a, event) = slice.read_resolved_event().unwrap();
            let (b, other) = buffered.read_resolved_event_into(&mut buf).unwrap();
            assert_eq!(a, ResolveResult::Bound(Namespace(expected.as_bytes())));
            assert_eq!(a, b);
            assert_eq!(event, other);
            if let Event::Empty(e) = event
                && e.name().as_ref() == b"q:a"
            {
                assert_eq!(
                    slice.resolver().resolve_attribute(QName(b"q:name")).0,
                    ResolveResult::Bound(Namespace(b"urn:b"))
                );
                assert_eq!(
                    slice.resolver().resolve_attribute(QName(b"name")).0,
                    ResolveResult::Unbound
                );
            }
        }
    }

    #[test]
    fn decoded_bindings_keep_reserved_prefix_and_count_checks() {
        for invalid in [
            r#"<r xmlns:p="urn:&missing;"/>"#,
            r#"<r xmlns:p="http://www.w3.org/XML/1998/namespac&#101;"/>"#,
            r#"<r xmlns:p="urn:&#x110000;"/>"#,
        ] {
            assert!(NsReader::from_str(invalid).read_event().is_err());
        }
        let mut reader = NsReader::from_str(r#"<r xmlns="urn:a" xmlns:q="urn:&#98;"/>"#);
        reader.resolver_mut().set_max_declarations_per_element(1);
        assert!(matches!(
            reader.read_event(),
            Err(quick_xml::Error::Namespace(
                NamespaceError::TooManyDeclarations(1)
            ))
        ));
    }
}
