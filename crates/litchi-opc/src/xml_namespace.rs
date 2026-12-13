//! Resolve XML namespace bindings once, at the scope that declares them.
//!
//! quick-xml's namespace stack stores the lexical attribute bytes. XML name
//! comparisons need the normalized value instead. Keep the token stream and
//! all offsets in the original byte domain, including when a binding shrinks.

use std::borrow::Cow;
use std::io::BufRead;
use std::ops::Deref;

use crate::xml_attributes::BytesStartExt as _;
use quick_xml::encoding::Decoder;
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceError, NamespaceResolver, QName, ResolveResult};
use quick_xml::reader::{Config, Reader};
use quick_xml::{Result, XmlVersion};

/// Decode one lexical declaration exactly once. In particular an escaped
/// ampersand followed by reference-like text stays literal.
///
/// # Errors
/// Rejects malformed XML character data and invalid references.
pub fn decoded_uri(value: &[u8], decoder: Decoder) -> Result<Cow<'_, str>> {
    Attribute {
        key: QName(b"xmlns"),
        value: Cow::Borrowed(value),
    }
    .decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
}

/// Resolve a namespace for display. A malformed reference retains its
/// original bytes, so a producer's unknown binding stays opaque.
pub fn read_uri(value: &[u8], decoder: Decoder) -> Cow<'_, [u8]> {
    match decoded_uri(value, decoder) {
        Ok(Cow::Owned(s)) => Cow::Owned(s.into_bytes()),
        Ok(Cow::Borrowed(s)) => Cow::Borrowed(s.as_bytes()),
        Err(_) => Cow::Borrowed(value),
    }
}

/// Enter a document read scope. Invalid URI references use lexical
/// matching. Attribute errors, reserved prefixes and limits still apply.
///
/// # Errors
/// Rejects invalid bindings, excessive depth or namespace limits.
#[inline]
pub fn push_read_bindings(
    resolver: &mut NamespaceResolver,
    element: &BytesStart<'_>,
    decoder: Decoder,
) -> Result<()> {
    enter(resolver, element, decoder, false)
}

/// Enter one element scope, resolving any XML references in the namespace declarations.
///
/// # Errors
/// Rejects excessive depth, invalid declarations or exceeded namespace limits.
#[inline]
pub fn push_bindings(
    resolver: &mut NamespaceResolver,
    element: &BytesStart<'_>,
    decoder: Decoder,
) -> Result<()> {
    enter(resolver, element, decoder, true)
}

#[inline]
fn enter(
    resolver: &mut NamespaceResolver,
    element: &BytesStart<'_>,
    decoder: Decoder,
    strict: bool,
) -> Result<()> {
    let depth = resolver.level().checked_add(1).ok_or_else(|| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidData,
            "XML namespace depth overflow",
        )
    })?;
    let raw = element.attributes_raw();
    if raw.len() < b"xmlns=\"\"".len() || memchr::memmem::find(raw, b"xmlns").is_none() {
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
    declarations(resolver, element, decoder, strict)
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
    strict: bool,
) -> Result<()> {
    let maximum = resolver.max_declarations_per_element();
    let mut count = 0;
    for attribute in element.checked_attributes() {
        let attribute = attribute?;
        if let Some(prefix) = attribute.key.as_namespace_binding() {
            if count >= maximum {
                return Err(NamespaceError::TooManyDeclarations(maximum).into());
            }
            if strict {
                let uri = decoded_uri(&attribute.value, decoder)?;
                resolver.add(prefix, Namespace(uri.as_bytes()))?;
            } else {
                let uri = read_uri(&attribute.value, decoder);
                resolver.add(prefix, Namespace(&uri))?;
            }
            count += 1;
        }
    }
    Ok(())
}

/// Both slice and buffered readers use the same resolver. Empty and end tags
/// retain their bindings until the caller has finished inspecting the event.
#[non_exhaustive]
pub struct NsReader<R> {
    reader: Reader<R>,
    resolver: NamespaceResolver,
    pending_pop: bool,
    strict: bool,
}

impl<R> NsReader<R> {
    /// Construct a namespace-aware reader over the original XML bytes.
    pub fn from_reader(source: R) -> Self {
        Self::new(Reader::from_reader(source))
    }

    /// For edits and identity checks, reject any declaration whose URI
    /// cannot be resolved. Ordinary document reads use [`Self::from_reader`].
    pub fn strict(source: R) -> Self {
        Self {
            strict: true,
            ..Self::from_reader(source)
        }
    }

    fn new(reader: Reader<R>) -> Self {
        Self {
            reader,
            resolver: NamespaceResolver::default(),
            pending_pop: false,
            strict: false,
        }
    }

    /// Configure the underlying XML parser.
    pub fn config_mut(&mut self) -> &mut Config {
        self.reader.config_mut()
    }

    #[inline]
    /// Bindings in scope for the most recently read event.
    pub fn resolver(&self) -> &NamespaceResolver {
        &self.resolver
    }

    /// Seed inherited bindings or set a per-element declaration limit.
    pub fn resolver_mut(&mut self) -> &mut NamespaceResolver {
        &mut self.resolver
    }

    #[inline]
    fn observe(&mut self, event: &Event<'_>) -> Result<()> {
        if self.pending_pop {
            self.resolver.pop();
        }
        self.pending_pop = matches!(event, Event::End(_) | Event::Empty(_));
        if let Event::Start(element) | Event::Empty(element) = event {
            enter(
                &mut self.resolver,
                element,
                self.reader.decoder(),
                self.strict,
            )?;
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
    /// Construct a namespace-aware reader over a UTF-8 string.
    #[allow(
        clippy::should_implement_trait,
        reason = "the reader borrows the input and parsing is lazy"
    )]
    pub fn from_str(xml: &'a str) -> Self {
        Self::new(Reader::from_str(xml))
    }

    #[inline]
    /// Read the next event without rewriting its attributes.
    ///
    /// # Errors
    /// Returns XML parsing and namespace errors.
    pub fn read_event(&mut self) -> Result<Event<'a>> {
        let event = self.reader.read_event()?;
        self.observe(&event)?;
        Ok(event)
    }

    #[inline]
    /// Read the next event with its resolved element namespace.
    ///
    /// # Errors
    /// Returns XML parsing and namespace errors.
    pub fn read_resolved_event(&mut self) -> Result<(ResolveResult<'_>, Event<'a>)> {
        let event = self.read_event()?;
        Ok(self.resolver.resolve_event(event))
    }

    /// Skip a complete subtree and leave its namespace scope.
    ///
    /// # Errors
    /// Returns XML parsing and namespace errors.
    pub fn read_to_end(&mut self, end: QName<'_>) -> Result<()> {
        self.reader.read_to_end(end)?;
        self.resolver.pop();
        Ok(())
    }
}

impl<R: BufRead> NsReader<R> {
    /// Read the next event into a caller-owned buffer.
    ///
    /// # Errors
    /// Returns XML parsing and namespace errors.
    pub fn read_event_into<'a>(&mut self, buffer: &'a mut Vec<u8>) -> Result<Event<'a>> {
        let event = self.reader.read_event_into(buffer)?;
        self.observe(&event)?;
        Ok(event)
    }

    /// Read a buffered event and resolve its namespace.
    ///
    /// # Errors
    /// Returns XML parsing and namespace errors.
    pub fn read_resolved_event_into<'a>(
        &mut self,
        buffer: &'a mut Vec<u8>,
    ) -> Result<(ResolveResult<'_>, Event<'a>)> {
        let event = self.read_event_into(buffer)?;
        Ok(self.resolver.resolve_event(event))
    }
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
    fn undeclaration_and_skipping_restore_the_outer_scope() {
        let mut reader = NsReader::from_str(
            r#"<r xmlns="urn:&#97;"><child xmlns=""><z/></child><s xmlns="urn:&#98;"><nested/></s><rest/></r>"#,
        );
        reader.read_event().unwrap();
        assert!(matches!(
            reader.read_resolved_event().unwrap().0,
            ResolveResult::Unbound
        ));
        reader.read_event().unwrap();
        reader.read_event().unwrap();
        let Event::Start(child) = reader.read_event().unwrap() else {
            panic!()
        };
        reader.read_to_end(child.name()).unwrap();
        assert_eq!(
            reader.read_resolved_event().unwrap().0,
            ResolveResult::Bound(Namespace(b"urn:a"))
        );
    }

    #[test]
    fn lexical_fallback_is_per_declaration_and_still_counts_toward_the_limit() {
        for value in ["urn:&missing;", "urn:&#0;", "urn:&#x110000;", "urn:&open"] {
            let xml = format!(r#"<q:x xmlns:q="urn:&#97;" xmlns="{value}"><y/></q:x>"#);
            let mut read = NsReader::from_str(&xml);
            assert_eq!(
                read.read_resolved_event().unwrap().0,
                ResolveResult::Bound(Namespace(b"urn:a"))
            );
            assert_eq!(
                read.read_resolved_event().unwrap().0,
                ResolveResult::Bound(Namespace(value.as_bytes()))
            );
            let mut bounded = NsReader::from_str(&xml);
            bounded.resolver_mut().set_max_declarations_per_element(1);
            assert!(matches!(
                bounded.read_event(),
                Err(quick_xml::Error::Namespace(
                    NamespaceError::TooManyDeclarations(1)
                ))
            ));
            assert!(NsReader::strict(xml.as_bytes()).read_event().is_err());
        }
    }

    #[test]
    fn decoded_bindings_keep_reserved_prefix_and_count_checks() {
        for invalid in [
            r#"<r xmlns:p="urn:&missing;"/>"#,
            r#"<r xmlns:p="http://www.w3.org/XML/1998/namespac&#101;"/>"#,
            r#"<r xmlns:p="urn:&#x110000;"/>"#,
        ] {
            assert!(NsReader::strict(invalid.as_bytes()).read_event().is_err());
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
