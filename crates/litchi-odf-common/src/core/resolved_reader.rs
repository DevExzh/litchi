//! XML event reader with normalized namespace declaration values.
//!
//! `quick_xml::reader::NsReader` resolves namespace declarations before it
//! returns the event.  Its resolver therefore sees the lexical attribute
//! bytes.  XML namespace values are attribute values, however, so character
//! references must be expanded before reserved-prefix checks.  This adapter
//! keeps the original event bytes and source positions while applying the
//! same resolver operations to normalized declaration values.

use crate::Error;
use crate::limits::{LimitKind, RawXmlLimitKind};
use quick_xml::{
    events::{BytesDecl, BytesStart, Event},
    name::{Namespace, NamespaceResolver, PrefixDeclaration, QName, ResolveResult},
    reader::Reader,
};
use std::{collections::HashSet, io, str};

use super::stream_xml::{
    XmlStreamLimits, reject_unknown_namespace, validate_event_bytes, validate_name, validate_qname,
    validate_references,
};

type Result<T> = std::result::Result<T, Error>;

/// A source-backed XML reader that resolves namespace declarations after XML
/// attribute-value normalization.
///
/// Events borrow the caller's event buffer exactly as they do with
/// [`quick_xml::reader::NsReader`].  Namespace declarations are copied into
/// the resolver's bounded internal table, while the original start-tag bytes
/// remain untouched for source-range consumers.
#[derive(Debug, Clone)]
pub struct ResolvedReader<'a> {
    reader: Reader<&'a [u8]>,
    resolver: NamespaceResolver,
    pending_pop: bool,
    active_bindings: usize,
    active_bytes: usize,
    depth: usize,
    declarations: Vec<DeclarationScope>,
    known: KnownPrefixes,
    ordinary: OrdinaryAttributes<'a>,
    attributes: usize,
    events: usize,
    limits: XmlStreamLimits,
    check_attribute_errors: bool,
    allow_empty_prefixed_namespace: bool,
    document: DocumentValidation,
}

/// Only scopes that declare a namespace have a budget to release.
#[derive(Debug, Clone, Copy)]
struct DeclarationScope {
    depth: usize,
    bindings: usize,
    bytes: usize,
}

/// Each bit records that the resolver has returned the standard URI for
/// this exact prefix since the most recent change to the bindings.
#[derive(Debug, Clone, Copy, Default)]
struct KnownPrefixes(u8);

impl KnownPrefixes {
    #[inline]
    fn resolve<'r>(
        &mut self,
        resolver: &'r NamespaceResolver,
        name: QName<'_>,
    ) -> ResolveResult<'r> {
        use crate::namespace::{
            DRAWNS, NUMBERNS, OFFICENS, PRESENTATIONNS, STYLENS, SVGNS, TABLENS, TEXTNS,
        };
        let prefix = name.prefix();
        let (bit, uri) = match prefix.as_ref().map(AsRef::as_ref) {
            Some(b"table") => (1, TABLENS),
            Some(b"text") => (2, TEXTNS),
            Some(b"style") => (4, STYLENS),
            Some(b"draw") => (8, DRAWNS),
            Some(b"office") => (16, OFFICENS),
            Some(b"number") => (32, NUMBERNS),
            Some(b"svg") => (64, SVGNS),
            Some(b"presentation") => (128, PRESENTATIONNS),
            _ => return resolver.resolve_prefix(prefix, true),
        };
        if self.0 & bit != 0 {
            return ResolveResult::Bound(Namespace(uri.as_bytes()));
        }
        let resolved = resolver.resolve_prefix(prefix, true);
        if matches!(resolved, ResolveResult::Bound(Namespace(value)) if value == uri.as_bytes()) {
            self.0 |= bit;
        }
        resolved
    }
}

/// The raw attribute list of a repeated tag may be charged directly if
/// quick-xml already checked every attribute and none was a binding.
/// Retain only slices of the original input, never a caller's read buffer.
#[derive(Clone)]
struct OrdinaryAttributes<'a> {
    source: &'a str,
    entries: [(&'a [u8], usize); 16],
}

impl std::fmt::Debug for OrdinaryAttributes<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("OrdinaryAttributes").finish_non_exhaustive()
    }
}

impl<'a> OrdinaryAttributes<'a> {
    fn new(source: &'a str) -> Self {
        Self {
            source: super::xml_offsets::XmlOffsets::reader_view(source),
            entries: [(&[], 0); 16],
        }
    }

    #[inline]
    fn slot(raw: &[u8]) -> usize {
        let n = raw.len();
        (n ^ usize::from(raw[n / 2]) ^ usize::from(raw[n.saturating_sub(2)])) & 15
    }

    fn remember(&mut self, raw: &[u8], end: u64, empty: bool, count: usize) {
        // The position is after '>' or '/>'. A lexical mismatch (e.g. a
        // different input origin) simply leaves the entry unpopulated.
        let end = (end as usize).saturating_sub(if empty { 2 } else { 1 });
        let start = end.saturating_sub(raw.len());
        if let Some(source) = self.source.get(start..end).map(str::as_bytes)
            && (std::ptr::eq(source, raw) || source == raw)
        {
            self.entries[Self::slot(raw)] = (source, count);
        }
    }
}

/// Check short, declaration-free lists without heap storage for duplicate
/// detection. A duplicate, a binding, a malformed list or a longer tag is
/// replayed by the full parser, including its original error and budget order.
fn ordinary_attribute_count(element: &BytesStart<'_>) -> Option<usize> {
    let mut keys = [&[][..]; 8];
    let mut count = 0;
    for raw in element.attributes().with_checks(false) {
        let attribute = raw.ok()?;
        if count == keys.len() || attribute.key.as_namespace_binding().is_some() {
            return None;
        }
        let key = attribute.key.into_inner();
        if keys[..count].contains(&key) {
            return None;
        }
        keys[count] = key;
        count += 1;
    }
    Some(count)
}

/// Where document validation stands in the XML document.
///
/// ```text
/// Start  --XML declaration--> Prolog
/// Start  --whitespace text, comment, PI--> Prolog
/// Prolog --whitespace text, comment, PI--> Prolog
/// Start | Prolog --root start tag--> Open
/// Start | Prolog --empty-element root--> Closed
/// Open   --end tag that returns to depth zero--> Closed
/// Closed --whitespace text, comment, PI--> Closed (accepted)
/// Closed --start or empty-element tag--> refused (content after the root)
/// Prolog | Open | Closed --XML declaration--> refused (only the first event may be one)
/// Start | Prolog | Closed --other text, CDATA, entity reference--> refused
/// Start | Prolog | Open | Closed --DOCTYPE--> refused
/// Closed --end of input--> accepted
/// Start | Prolog | Open --end of input--> refused (no complete root)
/// ```
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
enum DocumentPhase {
    #[default]
    Start,
    Prolog,
    Open,
    Closed,
}

#[derive(Debug, Clone, Copy, Default)]
struct DocumentValidation {
    enabled: bool,
    allow_unknown_namespaces: bool,
    depth: usize,
    phase: DocumentPhase,
}

/// Preserve typed reader failures while adding a stable parser context to
/// malformed-wire errors.  In particular, resource-limit and allocation
/// failures must not be flattened into a generic invalid-format message by a
/// family codec that consumes this reader.
#[must_use]
pub fn map_resolved_reader_error(error: Error, context: &'static str) -> litchi_core::Error {
    match litchi_core::Error::from(error) {
        litchi_core::Error::InvalidFormat(message) => {
            litchi_core::Error::InvalidFormat(format!("{context}: {message}"))
        },
        litchi_core::Error::ParseError(message) => {
            litchi_core::Error::ParseError(format!("{context}: {message}"))
        },
        other => other,
    }
}

impl<'a> ResolvedReader<'a> {
    /// Construct a reader over one UTF-8 XML source under an explicit policy.
    pub fn from_xml(source: &'a str, limits: XmlStreamLimits) -> Result<Self> {
        if source.len() as u64 > limits.max_bytes() {
            return Err(limit_error(
                RawXmlDimension::InputBytes,
                source.len() as u64,
                limits.max_bytes(),
            ));
        }
        Ok(Self {
            reader: Reader::from_str(source),
            resolver: NamespaceResolver::default(),
            pending_pop: false,
            active_bindings: 0,
            active_bytes: 0,
            depth: 0,
            declarations: Vec::new(),
            known: KnownPrefixes::default(),
            ordinary: OrdinaryAttributes::new(source),
            attributes: 0,
            events: 0,
            limits,
            check_attribute_errors: true,
            allow_empty_prefixed_namespace: false,
            document: DocumentValidation::default(),
        })
    }

    /// Construct a reader for one complete XML document.
    ///
    /// Unlike [`Self::from_xml`], this mode restores the bounded scanner's
    /// document-level validation while retaining the source-backed, zero-copy
    /// event stream. Callers that intentionally parse an XML fragment should
    /// use [`Self::from_xml`] instead.
    pub fn from_xml_document(source: &'a str, limits: XmlStreamLimits) -> Result<Self> {
        let mut reader = Self::from_xml(source, limits)?;
        reader.enable_document_validation();
        Ok(reader)
    }

    /// Enable complete-document validation before reading the first event.
    pub fn enable_document_validation(&mut self) {
        self.document.enabled = true;
        self.document.allow_unknown_namespaces = false;
        self.reader.config_mut().check_end_names = true;
        self.reader.config_mut().check_comments = true;
    }

    /// Enable complete XML structure validation while retaining opaque
    /// prefixes inherited from the containing package owner.
    ///
    /// A typed reader for an extracted fragment must reject malformed XML,
    /// duplicate roots, and malformed document-level declarations, but it
    /// cannot reject a vendor prefix whose declaration lives on the package
    /// owner's root.
    /// This mode applies the same structural and resource checks as
    /// [`Self::enable_document_validation`] while treating such prefixes as
    /// opaque names.
    pub fn enable_fragment_validation(&mut self) {
        self.document.enabled = true;
        self.document.allow_unknown_namespaces = true;
        self.reader.config_mut().check_end_names = true;
        self.reader.config_mut().check_comments = true;
    }

    /// Return the parser configuration.
    #[must_use]
    pub const fn config(&self) -> &quick_xml::reader::Config {
        self.reader.config()
    }

    /// Mutably access the parser configuration.
    pub fn config_mut(&mut self) -> &mut quick_xml::reader::Config {
        self.reader.config_mut()
    }

    /// Return the namespace resolver for the current event scope.
    #[must_use]
    pub const fn resolver(&self) -> &NamespaceResolver {
        &self.resolver
    }

    /// Return the current source position.
    #[must_use]
    pub const fn buffer_position(&self) -> u64 {
        self.reader.buffer_position()
    }

    /// Return the number of events admitted by this reader, including EOF.
    #[must_use]
    pub const fn event_count(&self) -> usize {
        self.events
    }

    /// Return the aggregate number of attributes admitted by this reader,
    /// including XML declaration attributes when document validation is on.
    #[must_use]
    pub const fn attribute_count(&self) -> usize {
        self.attributes
    }

    /// Return the decoder selected by the XML reader.
    #[must_use]
    pub const fn decoder(&self) -> quick_xml::encoding::Decoder {
        self.reader.decoder()
    }

    /// Read and resolve the next event while preserving its original bytes.
    ///
    /// Namespace declaration values are normalized before they are passed to
    /// `NamespaceResolver::add`, which admits legal escaped aliases such as
    /// `xmlns:xml="http:&#x2F;&#x2F;www.w3.org&#x2F;XML&#x2F;1998&#x2F;namespace"`.
    pub fn read_resolved_event_into<'b>(
        &mut self,
        buffer: &'b mut Vec<u8>,
    ) -> Result<(ResolveResult<'_>, Event<'b>)> {
        self.pop_pending_scope();
        self.admit_event()?;
        let start = self.reader.buffer_position();
        let event = self
            .reader
            .read_event_into(buffer)
            .map_err(map_reader_error)?;
        self.check_token_bytes(start)?;
        self.resolve_event(event, start)
    }

    /// Read and resolve the next event directly from the borrowed XML input.
    ///
    /// This is the zero-copy counterpart to
    /// [`Self::read_resolved_event_into`].  It is intended for source-backed
    /// callers whose event buffer is already the original input slice.
    pub fn read_resolved_event(&mut self) -> Result<(ResolveResult<'_>, Event<'a>)> {
        let (event, start) = self.next_slice_event()?;
        self.resolve_event(event, start)
    }

    /// Read an event and maintain its namespace scope under the same XML
    /// limits as the resolved reader. Callers can resolve selected names
    /// through [`Self::resolver`] before reading the next event.
    // Keep the borrowed event in the caller. An out-of-line return
    // copies the event and its error discriminant on every XML token.
    #[inline(always)]
    pub fn read_event(&mut self) -> Result<Event<'a>> {
        let (event, start) = self.next_slice_event()?;
        if self.document.enabled {
            return self.resolve_event(event, start).map(|(_, event)| event);
        }
        self.track_scope(&event)?;
        Ok(event)
    }

    /// Inspect an event with its in-scope namespace bindings. Applies the
    /// same checks as [`Self::read_event`] and keeps the event in the XML
    /// reader's return slot for consumers that only need a reference.
    ///
    /// # Errors
    ///
    /// Returns the XML or policy error before calling the visitor.
    #[inline]
    pub fn visit_event<T>(
        &mut self,
        visit: impl FnOnce(&NamespaceResolver, &Event<'a>) -> T,
    ) -> Result<T> {
        if self.document.enabled {
            let event = self.read_event()?;
            return Ok(visit(&self.resolver, &event));
        }
        let start = self.begin_slice_event()?;
        match self.reader.read_event() {
            Ok(ref event) => {
                self.check_token_bytes(start)?;
                self.track_scope(event)?;
                Ok(visit(&self.resolver, event))
            },
            Err(error) => Err(map_reader_error(error)),
        }
    }

    #[inline(always)]
    fn begin_slice_event(&mut self) -> Result<u64> {
        self.pop_pending_scope();
        self.admit_event()?;
        Ok(self.reader.buffer_position())
    }

    #[inline(always)]
    fn next_slice_event(&mut self) -> Result<(Event<'a>, u64)> {
        let start = self.begin_slice_event()?;
        let event = self.reader.read_event().map_err(map_reader_error)?;
        self.check_token_bytes(start)?;
        Ok((event, start))
    }

    /// Return the policy carried by this reader.
    #[must_use]
    pub const fn limits(&self) -> XmlStreamLimits {
        self.limits
    }

    /// Configure whether malformed attributes abort the read.
    ///
    /// Namespace-aware callers normally leave this enabled. A legacy source
    /// scanner may deliberately stop namespace discovery at the first
    /// malformed attribute and let its enclosing validator preserve that
    /// scanner's historical error precedence.
    pub const fn set_attribute_error_checks(&mut self, enabled: bool) {
        if enabled && !self.check_attribute_errors {
            // Lenient scans can admit duplicate keys. Never replay those
            // counts in a mode that requires qualified-name checks.
            self.ordinary.entries = [(&[], 0); 16];
        }
        self.check_attribute_errors = enabled;
    }

    /// Configure whether an empty URI may shadow a named prefix.
    ///
    /// XML namespace readers normally reject this form.  A legacy ODF
    /// scanner can retain it as an unbound prefix while preserving the
    /// historical deep-event behavior.
    pub const fn set_allow_empty_prefixed_namespace(&mut self, enabled: bool) {
        self.allow_empty_prefixed_namespace = enabled;
    }

    fn admit_event(&mut self) -> Result<()> {
        let observed = self.events.saturating_add(1);
        if observed > self.limits.max_events() {
            return Err(limit_error(
                RawXmlDimension::Events,
                observed as u64,
                self.limits.max_events() as u64,
            ));
        }
        self.events = observed;
        Ok(())
    }

    fn check_token_bytes(&self, start: u64) -> Result<()> {
        let observed = self.reader.buffer_position().saturating_sub(start);
        if observed > self.limits.max_token_bytes() as u64 {
            return Err(limit_error(
                RawXmlDimension::TokenBytes,
                observed,
                self.limits.max_token_bytes() as u64,
            ));
        }
        Ok(())
    }

    fn pop_pending_scope(&mut self) {
        if self.pending_pop {
            self.pop_scope();
            self.pending_pop = false;
        }
    }

    fn resolve_event<'event>(
        &mut self,
        event: Event<'event>,
        offset: u64,
    ) -> Result<(ResolveResult<'_>, Event<'event>)> {
        self.track_scope(&event)?;
        let namespace = match &event {
            Event::Start(element) | Event::Empty(element) => {
                self.known.resolve(&self.resolver, element.name())
            },
            Event::End(element) => self.known.resolve(&self.resolver, element.name()),
            _ => ResolveResult::Unbound,
        };
        if self.document.enabled {
            let allow_unknown_namespaces = self.document.allow_unknown_namespaces;
            validate_document_event(
                &mut self.document,
                &self.resolver,
                &mut self.attributes,
                self.limits,
                allow_unknown_namespaces,
                &namespace,
                &event,
                offset,
            )?;
        }
        Ok((namespace, event))
    }

    fn track_scope(&mut self, event: &Event<'_>) -> Result<()> {
        match event {
            Event::Start(element) => self.push(element, false)?,
            Event::Empty(element) => {
                self.push(element, true)?;
                self.pending_pop = true;
            },
            Event::End(_) => {
                self.pending_pop = true;
            },
            _ => {},
        }
        Ok(())
    }

    #[inline]
    fn push(&mut self, element: &BytesStart<'_>, empty: bool) -> Result<()> {
        let attempted_depth = self.depth.saturating_add(1);
        if attempted_depth > self.limits.max_depth() {
            return Err(limit_error(
                RawXmlDimension::Depth,
                attempted_depth as u64,
                self.limits.max_depth() as u64,
            ));
        }
        if attempted_depth > self.limits.max_namespace_scope_depth() {
            return Err(limit_error(
                RawXmlDimension::NamespaceScopeDepth,
                attempted_depth as u64,
                self.limits.max_namespace_scope_depth() as u64,
            ));
        }
        let next_level = self.resolver.level().checked_add(1).ok_or_else(|| {
            limit_error(
                RawXmlDimension::NamespaceScopeDepth,
                attempted_depth as u64,
                self.limits.max_namespace_scope_depth() as u64,
            )
        })?;
        self.resolver.set_level(next_level);
        let raw = element.attributes_raw();
        if raw.is_empty() {
            self.depth = attempted_depth;
            return Ok(());
        }
        let (previous, count) = self.ordinary.entries[OrdinaryAttributes::slot(raw)];
        if previous == raw && count <= self.limits.max_attributes().saturating_sub(self.attributes)
        {
            self.attributes += count;
            self.depth = attempted_depth;
            return Ok(());
        }
        if self.check_attribute_errors
            && !self.document.enabled
            && let Some(count) = ordinary_attribute_count(element)
            && count <= self.limits.max_attributes().saturating_sub(self.attributes)
        {
            self.ordinary
                .remember(raw, self.reader.buffer_position(), empty, count);
            self.attributes += count;
            self.depth = attempted_depth;
            return Ok(());
        }
        self.push_attributes(element, empty, attempted_depth)
    }

    #[inline(never)]
    fn push_attributes(
        &mut self,
        element: &BytesStart<'_>,
        empty: bool,
        attempted_depth: usize,
    ) -> Result<()> {
        let before = self.attributes;
        let mut declarations = 0usize;
        let mut declaration_bytes = 0usize;
        let mut complete = true;
        let mut attributes = element.attributes();
        // With document validation on, its expanded-name check refuses every
        // duplicate attribute (two equal qualified names have one expanded
        // name), so the qualified-name check is not repeated here.
        attributes.with_checks(self.check_attribute_errors && !self.document.enabled);
        for attribute in attributes {
            let attribute = match attribute {
                Ok(attribute) => attribute,
                Err(_error) if !self.check_attribute_errors => {
                    complete = false;
                    break;
                },
                Err(error) => {
                    return Err(Error::from(litchi_core::Error::InvalidFormat(format!(
                        "XML attribute parsing error: {error}"
                    ))));
                },
            };
            let observed_attributes = self.attributes.saturating_add(1);
            if observed_attributes > self.limits.max_attributes() {
                return Err(limit_error(
                    RawXmlDimension::Attributes,
                    observed_attributes as u64,
                    self.limits.max_attributes() as u64,
                ));
            }
            self.attributes = observed_attributes;
            let Some(prefix) = attribute.key.as_namespace_binding() else {
                continue;
            };
            let observed_declarations = declarations.saturating_add(1);
            if observed_declarations > self.limits.max_namespace_declarations() {
                return Err(limit_error(
                    RawXmlDimension::NamespaceDeclarations,
                    observed_declarations as u64,
                    self.limits.max_namespace_declarations() as u64,
                ));
            }
            declarations = observed_declarations;
            let prefix_bytes = match prefix {
                PrefixDeclaration::Default => None,
                PrefixDeclaration::Named(value) => {
                    if value.is_empty() {
                        return Err(Error::from(litchi_core::Error::InvalidFormat(
                            "ODF namespace declaration has an empty prefix".to_string(),
                        )));
                    }
                    if value.len() > self.limits.max_namespace_prefix_bytes() {
                        return Err(limit_error(
                            RawXmlDimension::NamespacePrefixBytes,
                            value.len() as u64,
                            self.limits.max_namespace_prefix_bytes() as u64,
                        ));
                    }
                    Some(value)
                },
            };
            let active_bindings =
                self.active_bindings
                    .checked_add(declarations)
                    .ok_or_else(|| {
                        limit_error(
                            RawXmlDimension::NamespaceBindings,
                            u64::MAX,
                            self.limits.max_namespace_bindings() as u64,
                        )
                    })?;
            if active_bindings > self.limits.max_namespace_bindings() {
                return Err(limit_error(
                    RawXmlDimension::NamespaceBindings,
                    active_bindings as u64,
                    self.limits.max_namespace_bindings() as u64,
                ));
            }
            // Normalize from the lexical bytes before constructing the
            // resolver namespace.  In particular, this admits escaped URI
            // aliases while preserving the original event bytes and avoids
            // an unbounded `Attribute::normalized_value` allocation.
            let normalized = crate::namespace::normalize_namespace_uri(
                attribute.value.as_ref(),
                self.reader.decoder(),
                "ODF namespace declaration",
                self.limits.max_namespace_uri_bytes(),
            )?;
            let binding_bytes = prefix_bytes
                .map_or(0, |prefix| prefix.len())
                .checked_add(normalized.len())
                .ok_or_else(|| {
                    limit_error(
                        RawXmlDimension::NamespaceBytes,
                        u64::MAX,
                        self.limits.max_namespace_bytes() as u64,
                    )
                })?;
            declaration_bytes = declaration_bytes
                .checked_add(binding_bytes)
                .ok_or_else(|| {
                    limit_error(
                        RawXmlDimension::NamespaceBytes,
                        u64::MAX,
                        self.limits.max_namespace_bytes() as u64,
                    )
                })?;
            let active_bytes = self
                .active_bytes
                .checked_add(declaration_bytes)
                .ok_or_else(|| {
                    limit_error(
                        RawXmlDimension::NamespaceBytes,
                        u64::MAX,
                        self.limits.max_namespace_bytes() as u64,
                    )
                })?;
            if active_bytes > self.limits.max_namespace_bytes() {
                return Err(limit_error(
                    RawXmlDimension::NamespaceBytes,
                    active_bytes as u64,
                    self.limits.max_namespace_bytes() as u64,
                ));
            }
            if !(self.allow_empty_prefixed_namespace
                && prefix_bytes.is_some()
                && normalized.is_empty())
            {
                crate::namespace::validate_normalized_namespace_binding(
                    prefix_bytes,
                    normalized.as_ref(),
                    "ODF namespace declaration",
                )?;
            }
            if declarations == 1 {
                self.declarations.try_reserve(1).map_err(|source| {
                    Error::from(litchi_core::Error::Allocation {
                        resource: "ODF namespace scope",
                        source,
                    })
                })?;
                self.known = KnownPrefixes::default();
            }
            self.resolver
                .add(prefix, Namespace(normalized.as_bytes()))
                .map_err(|error| {
                    Error::from(litchi_core::Error::InvalidFormat(format!(
                        "ODF namespace declaration: {error}"
                    )))
                })?;
        }
        self.depth = attempted_depth;
        if declarations != 0 {
            self.active_bindings += declarations;
            self.active_bytes += declaration_bytes;
            self.declarations.push(DeclarationScope {
                depth: attempted_depth,
                bindings: declarations,
                bytes: declaration_bytes,
            });
        } else if complete && !self.document.enabled {
            // Switching from deferred to strict checks clears every entry,
            // so complete lists can be reused within either mode.
            self.ordinary.remember(
                element.attributes_raw(),
                self.reader.buffer_position(),
                empty,
                self.attributes - before,
            );
        }
        Ok(())
    }

    fn pop_scope(&mut self) {
        // A failed push may have advanced the resolver before the caller
        // resumed reading. Never reuse a cached binding across such a pop.
        if usize::from(self.resolver.level()) != self.depth {
            self.known = KnownPrefixes::default();
        }
        self.resolver.pop();
        if self
            .declarations
            .last()
            .is_some_and(|scope| scope.depth == self.depth)
            && let Some(scope) = self.declarations.pop()
        {
            self.active_bindings = self.active_bindings.saturating_sub(scope.bindings);
            self.active_bytes = self.active_bytes.saturating_sub(scope.bytes);
            self.known = KnownPrefixes::default();
        }
        self.depth = self.depth.saturating_sub(1);
    }
}

fn validate_document_event(
    state: &mut DocumentValidation,
    resolver: &NamespaceResolver,
    attributes: &mut usize,
    limits: XmlStreamLimits,
    allow_unknown_namespaces: bool,
    namespace: &ResolveResult<'_>,
    event: &Event<'_>,
    offset: u64,
) -> Result<()> {
    validate_event_bytes(event, offset)?;
    match event {
        Event::Start(element) => {
            if state.phase == DocumentPhase::Closed {
                return Err(invalid_xml(offset, "content appears after the XML root"));
            }
            if state.depth >= limits.max_depth() {
                return Err(limit_error(
                    RawXmlDimension::Depth,
                    state.depth.saturating_add(1) as u64,
                    limits.max_depth() as u64,
                ));
            }
            if state.depth == 0 {
                if state.phase == DocumentPhase::Open {
                    return Err(invalid_xml(offset, "XML document has more than one root"));
                }
                state.phase = DocumentPhase::Open;
            }
            validate_start_event(
                resolver,
                namespace,
                element,
                offset,
                allow_unknown_namespaces,
            )?;
            state.depth += 1;
        },
        Event::Empty(element) => {
            if state.phase == DocumentPhase::Closed {
                return Err(invalid_xml(offset, "content appears after the XML root"));
            }
            if state.depth >= limits.max_depth() {
                return Err(limit_error(
                    RawXmlDimension::Depth,
                    state.depth.saturating_add(1) as u64,
                    limits.max_depth() as u64,
                ));
            }
            if state.depth == 0 {
                if state.phase == DocumentPhase::Open {
                    return Err(invalid_xml(offset, "XML document has more than one root"));
                }
                state.phase = DocumentPhase::Closed;
            }
            validate_start_event(
                resolver,
                namespace,
                element,
                offset,
                allow_unknown_namespaces,
            )?;
        },
        Event::End(element) => {
            if state.depth == 0 {
                return Err(invalid_xml(offset, "XML document has an unmatched end tag"));
            }
            validate_qname(element.name().as_ref(), offset, "end element")?;
            if !allow_unknown_namespaces {
                reject_unknown_namespace(namespace, offset)?;
            }
            state.depth -= 1;
            if state.depth == 0 {
                state.phase = DocumentPhase::Closed;
            }
        },
        Event::Decl(declaration) => {
            match state.phase {
                DocumentPhase::Start => state.phase = DocumentPhase::Prolog,
                DocumentPhase::Prolog | DocumentPhase::Open | DocumentPhase::Closed => {
                    return Err(invalid_xml(
                        offset,
                        "XML declaration is not the first document event",
                    ));
                },
            }
            validate_declaration(resolver, declaration, attributes, limits, offset)?;
        },
        Event::DocType(_) => {
            return Err(invalid_xml(
                offset,
                "DTD and DOCTYPE declarations are prohibited",
            ));
        },
        Event::GeneralRef(reference) => {
            if state.depth == 0 || state.phase == DocumentPhase::Closed {
                return Err(invalid_xml(
                    offset,
                    "entity reference appears outside the XML root",
                ));
            }
            if !crate::validation::valid_xml_reference(reference) {
                return Err(invalid_xml(
                    offset,
                    "undeclared or invalid XML entity reference",
                ));
            }
        },
        Event::CData(_) => {
            if state.depth == 0 || state.phase == DocumentPhase::Closed {
                return Err(invalid_xml(offset, "CDATA appears outside the XML root"));
            }
        },
        Event::Text(text) => {
            let bytes: &[u8] = text;
            if state.depth == 0
                && !bytes
                    .iter()
                    .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
            {
                return Err(invalid_xml(
                    offset,
                    "non-whitespace text appears outside the XML root",
                ));
            }
        },
        Event::Comment(_) | Event::PI(_) => {
            if let Event::PI(instruction) = event {
                let target = instruction.target();
                validate_name(target, offset, "processing-instruction target")?;
                if target.eq_ignore_ascii_case(b"xml") {
                    return Err(invalid_xml(
                        offset,
                        "processing-instruction target 'xml' is reserved",
                    ));
                }
            }
        },
        Event::Eof => {
            return match state.phase {
                DocumentPhase::Start | DocumentPhase::Prolog | DocumentPhase::Open => Err(
                    invalid_xml(offset, "XML document has no single complete root element"),
                ),
                DocumentPhase::Closed => Ok(()),
            };
        },
    }
    if state.phase == DocumentPhase::Start {
        state.phase = DocumentPhase::Prolog;
    }
    Ok(())
}

fn validate_start_event(
    resolver: &NamespaceResolver,
    namespace: &ResolveResult<'_>,
    element: &BytesStart<'_>,
    offset: u64,
    allow_unknown_namespaces: bool,
) -> Result<()> {
    validate_qname(element.name().as_ref(), offset, "element")?;
    if element
        .name()
        .prefix()
        .is_some_and(|prefix| prefix.as_ref() == b"xmlns")
    {
        return Err(invalid_xml(
            offset,
            "the xmlns prefix is reserved for namespace declarations",
        ));
    }
    if !allow_unknown_namespaces {
        reject_unknown_namespace(namespace, offset)?;
    }

    // Expanded names seen on this element, compared linearly: elements have
    // few attributes, and the borrowed keys avoid the per-attribute
    // allocations and hashing of a set. The duplicate rule is unchanged.
    let mut expanded_names = [(ExpandedNamespace::Unbound, &[][..]); LINEAR_EXPANDED_NAMES];
    let mut used = 0;
    let mut expanded_set: Option<HashSet<(ExpandedNamespace<'_>, &[u8])>> = None;
    // quick-xml's duplicate check compares qualified names; the
    // expanded-name check below refuses every such duplicate as well, so
    // the attributes are read without it.
    for attribute in element.attributes().with_checks(false) {
        let attribute = attribute
            .map_err(|error| invalid_xml(offset, format!("malformed XML attribute: {error}")))?;
        validate_qname(attribute.key.as_ref(), offset, "attribute")?;
        let value = attribute.value.as_ref();
        // One vectorizable pass classifies the value; the checks below then run
        // only where it found something, in the same order and with the same
        // errors as the four scans they replace.
        let mut non_ascii = false;
        let mut special = false;
        for &byte in value {
            non_ascii |= byte >= 0x80;
            special |= (byte < 0x20) | (byte == b'<') | (byte == b'&');
        }
        if non_ascii {
            str::from_utf8(value).map_err(|error| {
                invalid_xml(offset, format!("XML attribute is not UTF-8: {error}"))
            })?;
        }
        if special || non_ascii {
            if value.contains(&b'<') {
                return Err(invalid_xml(
                    offset,
                    "XML attribute values cannot contain an unescaped '<'",
                ));
            }
            if value
                .iter()
                .any(|byte| !matches!(*byte, 0x09 | 0x0A | 0x0D | 0x20..=0x7F) && *byte < 0x80)
            {
                return Err(invalid_xml(
                    offset,
                    "XML attribute contains a forbidden control",
                ));
            }
            validate_references(value, offset)?;
        }
        let (local, prefix) = attribute.key.decompose();
        let resolved = resolver.resolve_prefix(prefix, false);
        let namespace = match resolved {
            ResolveResult::Bound(Namespace(uri)) => ExpandedNamespace::Bound(uri),
            ResolveResult::Unbound => ExpandedNamespace::Unbound,
            ResolveResult::Unknown(_) if allow_unknown_namespaces => {
                // Unknown bindings retain the exact prefix as a distinct
                // key. The tag holds these bytes for the whole check.
                ExpandedNamespace::Unknown(prefix.map(|name| name.into_inner()))
            },
            ResolveResult::Unknown(_) => {
                reject_unknown_namespace(&resolved, offset)?;
                unreachable!("unknown namespace was rejected")
            },
        };
        let local = local.into_inner();
        let key = (namespace, local);
        let duplicate = if let Some(set) = &mut expanded_set {
            !set.insert(key)
        } else if used == expanded_names.len() {
            let mut set = HashSet::from(expanded_names);
            let duplicate = !set.insert(key);
            expanded_set = Some(set);
            duplicate
        } else {
            let duplicate = expanded_names[..used]
                .iter()
                .any(|(seen, seen_local)| *seen_local == local && *seen == namespace);
            expanded_names[used] = key;
            used += 1;
            duplicate
        };
        if duplicate {
            return Err(invalid_xml(offset, "duplicate XML attribute expanded name"));
        }
    }
    Ok(())
}

/// Attributes compared pairwise before the duplicate check switches to a set.
const LINEAR_EXPANDED_NAMES: usize = 16;

/// The namespace part of an attribute's expanded name, as the duplicate
/// check compares it: a bound URI, no namespace, or (when unknown prefixes
/// are admitted) the opaque prefix in its own key space.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum ExpandedNamespace<'r> {
    Bound(&'r [u8]),
    Unbound,
    Unknown(Option<&'r [u8]>),
}

fn validate_declaration(
    resolver: &NamespaceResolver,
    declaration: &BytesDecl<'_>,
    attributes: &mut usize,
    limits: XmlStreamLimits,
    offset: u64,
) -> Result<()> {
    declaration
        .xml_version()
        .map_err(|error| invalid_xml(offset, format!("invalid XML declaration: {error}")))?;
    if let Some(encoding) = declaration.encoding() {
        let encoding = encoding.map_err(|error| {
            invalid_xml(offset, format!("invalid XML declaration encoding: {error}"))
        })?;
        if !encoding.eq_ignore_ascii_case(b"utf-8") {
            return Err(invalid_xml(
                offset,
                "XML declaration names an encoding other than UTF-8",
            ));
        }
    }
    if let Some(standalone) = declaration.standalone() {
        let standalone = standalone.map_err(|error| {
            invalid_xml(
                offset,
                format!("invalid XML declaration standalone: {error}"),
            )
        })?;
        if !matches!(standalone.as_ref(), b"yes" | b"no") {
            return Err(invalid_xml(
                offset,
                "XML declaration standalone must be 'yes' or 'no'",
            ));
        }
    }

    let content = str::from_utf8(declaration.as_ref())
        .map_err(|error| invalid_xml(offset, format!("XML declaration is not UTF-8: {error}")))?;
    let declaration_start = BytesStart::from_content(content, 3);
    let mut order = 0u8;
    for attribute in declaration_start.attributes().with_checks(true) {
        let attribute = attribute
            .map_err(|error| invalid_xml(offset, format!("malformed XML declaration: {error}")))?;
        let observed = (*attributes).saturating_add(1);
        *attributes = observed;
        if observed > limits.max_attributes() {
            return Err(limit_error(
                RawXmlDimension::Attributes,
                observed as u64,
                limits.max_attributes() as u64,
            ));
        }
        validate_qname(attribute.key.as_ref(), offset, "declaration attribute")?;
        if attribute.key.prefix().is_some() {
            return Err(invalid_xml(
                offset,
                "XML declaration attributes must be unprefixed",
            ));
        }
        order = match (order, attribute.key.as_ref()) {
            (0, b"version") => 1,
            (1, b"encoding") => 2,
            (1 | 2, b"standalone") => 3,
            _ => {
                return Err(invalid_xml(
                    offset,
                    "XML declaration attributes are missing, duplicated, or out of order",
                ));
            },
        };
        let (resolved, _) = resolver.resolve_attribute(attribute.key);
        reject_unknown_namespace(&resolved, offset)?;
        validate_references(attribute.value.as_ref(), offset)?;
    }
    if order == 0 {
        return Err(invalid_xml(
            offset,
            "XML declaration is missing its version",
        ));
    }
    Ok(())
}

#[derive(Clone, Copy)]
enum RawXmlDimension {
    InputBytes,
    Depth,
    Events,
    Attributes,
    TokenBytes,
    NamespaceScopeDepth,
    NamespaceDeclarations,
    NamespaceBindings,
    NamespaceBytes,
    NamespacePrefixBytes,
}

fn limit_error(dimension: RawXmlDimension, observed: u64, maximum: u64) -> Error {
    Error::Limit {
        kind: LimitKind::RawXml(dimension.kind()),
        observed,
        maximum,
    }
}

impl RawXmlDimension {
    const fn kind(self) -> RawXmlLimitKind {
        match self {
            Self::InputBytes => RawXmlLimitKind::InputBytes,
            Self::Depth => RawXmlLimitKind::Depth,
            Self::Events => RawXmlLimitKind::Events,
            Self::Attributes => RawXmlLimitKind::Attributes,
            Self::TokenBytes => RawXmlLimitKind::TokenBytes,
            Self::NamespaceScopeDepth => RawXmlLimitKind::NamespaceScopeDepth,
            Self::NamespaceDeclarations => RawXmlLimitKind::NamespaceDeclarations,
            Self::NamespaceBindings => RawXmlLimitKind::NamespaceBindings,
            Self::NamespaceBytes => RawXmlLimitKind::NamespaceBytes,
            Self::NamespacePrefixBytes => RawXmlLimitKind::NamespacePrefixBytes,
        }
    }
}

fn map_reader_error(error: quick_xml::Error) -> Error {
    match error {
        quick_xml::Error::Io(source) => Error::from(litchi_core::Error::Io(io::Error::new(
            source.kind(),
            source.to_string(),
        ))),
        quick_xml::Error::Encoding(source) => Error::from(litchi_core::Error::InvalidFormat(
            format!("XML encoding error: {source}"),
        )),
        other => Error::from(litchi_core::Error::InvalidFormat(format!(
            "XML parsing error: {other}"
        ))),
    }
}

fn invalid_xml(offset: u64, message: impl Into<String>) -> Error {
    Error::from(super::stream_xml::invalid_xml(offset, message))
}

#[cfg(test)]
mod limit_tests {
    use super::{Error, Event, LimitKind, RawXmlLimitKind, ResolvedReader, XmlStreamLimits};

    #[test]
    fn each_reference_and_eof_consumes_an_event() {
        let xml = "<r>&amp;&#65;</r>";
        let open = |events| {
            ResolvedReader::from_xml_document(
                xml,
                XmlStreamLimits::new(xml.len() as u64, 1, events, 1, 8).unwrap(),
            )
            .unwrap()
        };
        let mut reader = open(5);
        assert!(matches!(
            reader.read_resolved_event().unwrap().1,
            Event::Start(_)
        ));
        for spelling in [b"amp".as_slice(), b"#65"] {
            assert!(matches!(reader.read_resolved_event().unwrap().1,
                Event::GeneralRef(reference) if &*reference == spelling));
        }
        assert!(matches!(
            reader.read_resolved_event().unwrap().1,
            Event::End(_)
        ));
        assert!(matches!(
            reader.read_resolved_event().unwrap().1,
            Event::Eof
        ));
        assert_eq!(reader.event_count(), 5);

        let mut reader = open(4);
        for _ in 0..4 {
            reader.read_resolved_event().unwrap();
        }
        assert!(matches!(
            reader.read_resolved_event(),
            Err(Error::Limit {
                kind: LimitKind::RawXml(RawXmlLimitKind::Events),
                observed: 5,
                maximum: 4
            })
        ));
    }
}

#[cfg(test)]
mod cache_tests {
    use super::*;
    use crate::namespace::{OFFICENS, TABLENS, TEXTNS};

    fn namespace_view(ns: ResolveResult<'_>) -> (u8, Vec<u8>) {
        match ns {
            ResolveResult::Unbound => (0, Vec::new()),
            ResolveResult::Bound(Namespace(uri)) => (1, uri.to_vec()),
            ResolveResult::Unknown(prefix) => (2, prefix),
        }
    }

    #[test]
    fn event_visitors_observe_scope_exit_and_fail_before_the_visit_on_limit() {
        let xml = r#"<p:r xmlns:p="outer"><p:x xmlns:p="inner"/><p:x/><p:y n="1"/></p:r>"#;
        for document in [false, true] {
            let mut reader =
                ResolvedReader::from_xml(xml, XmlStreamLimits::new(256, 4, 12, 2, 128).unwrap())
                    .unwrap();
            if document {
                reader.enable_document_validation();
            }
            for expected in ["outer", "inner", "outer"] {
                reader
                    .visit_event(|resolver, event| {
                        let (Event::Start(tag) | Event::Empty(tag)) = event else {
                            panic!("expected element")
                        };
                        assert_eq!(
                            namespace_view(resolver.resolve_element(tag.name()).0),
                            (1, expected.as_bytes().to_vec())
                        );
                    })
                    .unwrap();
            }
            let error = reader
                .visit_event(|_, _| panic!("unexpected visit"))
                .unwrap_err();
            assert!(matches!(
                error,
                Error::Limit {
                    kind: LimitKind::RawXml(RawXmlLimitKind::Attributes),
                    observed: 3,
                    maximum: 2
                }
            ));
        }
    }

    #[test]
    fn prefix_hits_follow_normalized_bindings_and_scope_exit() {
        let escaped = TABLENS.replace(':', "&#58;");
        let xml = format!(
            r#"<table:r xmlns:table="{escaped}" xmlns:text="{TEXTNS}" xmlns="{OFFICENS}">
                <table:x/><text:t/><table:x xmlns:table="urn:other"/>
                <table:x/><text:t xmlns:text=""><text:t/></text:t><text:t/>
                <u xmlns="urn:default"><v/></u><v/><unknown:x/>
                <r xmlns:table="{TEXTNS}"><table:x/><table:x/></r>
                <table:x/><text:t/></table:r>"#
        );
        for buffered in [false, true] {
            let mut reader =
                ResolvedReader::from_xml(&xml, XmlStreamLimits::default_value()).unwrap();
            reader.set_allow_empty_prefixed_namespace(true);
            let mut buf = Vec::new();
            loop {
                buf.clear();
                let (ns, event) = if buffered {
                    reader.read_resolved_event_into(&mut buf)
                } else {
                    reader.read_resolved_event()
                }
                .unwrap();
                let actual = namespace_view(ns);
                let eof = matches!(event, Event::Eof);
                let (expected, _) = reader.resolver().resolve_event(event);
                assert_eq!(actual, namespace_view(expected));
                if eof {
                    break;
                }
            }
            assert_eq!(reader.active_bindings, 0);
            assert_eq!(reader.active_bytes, 0);
            assert!(reader.declarations.is_empty());
        }
    }

    #[test]
    fn cache_replays_counts_and_preserves_the_first_excess_attribute() {
        for buffered in [false, true] {
            let xml = "\u{feff}<r><a x='0' y='1'/><b x='0' y='1'/><c x='0' y='1'/></r>";
            let mut reader =
                ResolvedReader::from_xml(xml, XmlStreamLimits::new(128, 4, 10, 5, 64).unwrap())
                    .unwrap();
            let mut buf = Vec::new();
            for count in [0, 2, 4] {
                buf.clear();
                if buffered {
                    reader.read_resolved_event_into(&mut buf).unwrap();
                } else {
                    reader.read_resolved_event().unwrap();
                }
                assert_eq!(reader.attribute_count(), count);
                assert!(reader.declarations.is_empty());
            }
            assert!(reader.ordinary.entries.iter().any(|e| e.1 == 2));
            assert!(matches!(
                reader.read_resolved_event(),
                Err(Error::Limit {
                    kind: LimitKind::RawXml(RawXmlLimitKind::Attributes),
                    observed: 6,
                    maximum: 5
                })
            ));
            assert_eq!(reader.attribute_count(), 5);
        }
    }

    #[test]
    fn deferred_checks_cache_complete_lists_in_original_utf8_bytes() {
        for buffered in [false, true] {
            for prefix in ["", "\u{feff}"] {
                let attrs = " x='🙂' y='é'";
                let xml =
                    format!("{prefix}<r>文<p{attrs}/><p{attrs}/><p x='1' broken/><p x='1'/></r>");
                let mut reader = ResolvedReader::from_xml(
                    &xml,
                    XmlStreamLimits::new(128, 4, 10, 5, 64).unwrap(),
                )
                .unwrap();
                reader.set_attribute_error_checks(false);
                let mut buf = Vec::new();
                for count in [0, 0, 2, 4, 5] {
                    if buffered {
                        buf.clear();
                        reader.read_resolved_event_into(&mut buf).unwrap();
                    } else {
                        reader.read_event().unwrap();
                    }
                    assert_eq!(reader.attribute_count(), count);
                }
                let cached = reader
                    .ordinary
                    .entries
                    .iter()
                    .filter(|(raw, _)| !raw.is_empty())
                    .copied()
                    .collect::<Vec<_>>();
                assert_eq!(cached, [(attrs.as_bytes(), 2)]);
                reader.set_attribute_error_checks(true);
                assert!(
                    reader
                        .ordinary
                        .entries
                        .iter()
                        .all(|(raw, _)| raw.is_empty())
                );
                assert!(matches!(
                    reader.read_event(),
                    Err(Error::Limit {
                        kind: LimitKind::RawXml(RawXmlLimitKind::Attributes),
                        observed: 6,
                        maximum: 5
                    })
                ));
            }
        }
    }

    #[test]
    fn lenient_or_duplicate_lists_never_seed_a_strict_hit() {
        for raw in [" x='1' x='2'", " x='1' broken"] {
            let xml = format!("<r><a{raw}/><b{raw}/></r>");
            let mut reader =
                ResolvedReader::from_xml(&xml, XmlStreamLimits::default_value()).unwrap();
            reader.set_attribute_error_checks(false);
            reader.read_resolved_event().unwrap();
            reader.read_resolved_event().unwrap();
            reader.set_attribute_error_checks(true);
            assert!(reader.read_resolved_event().is_err());
        }
    }

    #[test]
    fn ordinary_lists_preserve_duplicate_and_budget_precedence() {
        for count in [1, 7, 8, 9, 20] {
            let attrs = (0..count).map(|i| format!(" a{i}='v'")).collect::<String>();
            let xml = format!("<r{attrs} a0='x'/>");
            let mut reader =
                ResolvedReader::from_xml(&xml, XmlStreamLimits::default_value()).unwrap();
            let error = reader.read_event().unwrap_err();
            assert!(error.to_string().contains("attribute parsing error"));
            assert_eq!(reader.attribute_count(), count);
            if count > 1 {
                let limits = XmlStreamLimits::new(1024, 4, 10, count - 1, 1024).unwrap();
                let mut reader = ResolvedReader::from_xml(&xml, limits).unwrap();
                assert!(matches!(
                    reader.read_event(),
                    Err(Error::Limit {
                        kind: LimitKind::RawXml(RawXmlLimitKind::Attributes),
                        ..
                    })
                ));
            }
        }
    }

    #[test]
    fn a_cached_attribute_list_cannot_hide_a_new_binding() {
        let xml = "<r><a x='1'/><b x='1' xmlns:p='urn:test'><p:c/></b><p:c/></r>";
        let mut reader = ResolvedReader::from_xml(xml, XmlStreamLimits::default_value()).unwrap();
        for _ in 0..3 {
            reader.read_resolved_event().unwrap();
        }
        assert_eq!(
            namespace_view(reader.read_resolved_event().unwrap().0),
            (1, b"urn:test".to_vec())
        );
        reader.read_resolved_event().unwrap();
        assert_eq!(
            namespace_view(reader.read_resolved_event().unwrap().0),
            (2, b"p".to_vec())
        );
    }
}

#[cfg(test)]
mod expanded_name_tests {
    use super::*;

    #[test]
    fn expanded_aliases_and_unknown_prefixes_across_the_inline_limit() {
        for count in [0, 1, 14, 15, 16, 17, 31, 32, 64] {
            let mut xml = String::from("<r xmlns:p='same' xmlns:q='same' p:x='1' a:x='2'");
            for i in 0..count {
                xml.push_str(&format!(" k{i}='v'"));
            }
            for (suffix, duplicate) in [
                (" q:x='3'/>", true),
                (" a:x='3'/>", true),
                (" b:x='3'/>", false),
            ] {
                let input = format!("{xml}{suffix}");
                let mut reader =
                    ResolvedReader::from_xml(&input, XmlStreamLimits::default_value()).unwrap();
                reader.enable_fragment_validation();
                let result = reader.read_resolved_event();
                if duplicate {
                    assert!(
                        result
                            .unwrap_err()
                            .to_string()
                            .contains("duplicate XML attribute expanded name")
                    );
                } else {
                    assert!(result.is_ok());
                }
            }
        }
    }
}
