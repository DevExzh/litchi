//! ODS host navigation and bounded XML replacement.
//!
//! The calculation-settings element itself is parsed and written exclusively
//! by `litchi-odf-common::calculation`.  This codec only identifies its legal
//! ODS host and performs checked byte-range replacement around that element.

use litchi_core::{Error, Result};
use litchi_odf_common::calculation::{Settings, write};
use quick_xml::encoding::Decoder;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;

const OFFICE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TABLE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:table:1.0";
pub(crate) const MAX_XML_BYTES: usize = 64 * 1024 * 1024;
const MAX_EVENTS: usize = 1_000_000;
const MAX_DEPTH: usize = 256;

/// A byte span for one XML element.
#[derive(Debug, Clone)]
pub(crate) struct Span {
    pub(crate) start: usize,
    pub(crate) tag_end: usize,
    pub(crate) end: usize,
    pub(crate) empty: bool,
    pub(crate) qname: String,
}

/// The legal spreadsheet host and its optional owned child.
#[derive(Debug, Clone)]
pub(crate) struct Location {
    pub(crate) spreadsheet: Span,
    pub(crate) calculation: Option<Span>,
    pub(crate) opaque: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    Document,
    Body,
    Workbook,
    Calculation,
    Other,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NamespaceKind {
    Office,
    Table,
    Other,
}

/// Where the scan stands relative to the document element.
///
/// ```text
/// Prolog --root start tag--> Open
/// Prolog --empty-element root--> Closed
/// Open   --root end tag--> Closed
/// Closed --start tag or empty element--> error (more than one root element)
/// ```
///
/// A declaration, a DOCTYPE, text, CDATA, a comment, a processing
/// instruction and an entity reference are accepted in every phase and leave
/// it unchanged. The end of input is accepted only in `Closed`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
enum RootPhase {
    #[default]
    Prolog,
    Open,
    Closed,
}

#[derive(Debug)]
struct OpenElement {
    kind: Kind,
    start: usize,
    tag_end: usize,
    qname: String,
}

/// Enforce the pre-parse byte-size limit of the calculation-settings source.
pub(crate) fn validate_size(xml: &str) -> Result<()> {
    if xml.len() > MAX_XML_BYTES {
        return Err(Error::InvalidFormat(
            "ODS calculation-settings source exceeds the size limit".to_string(),
        ));
    }
    Ok(())
}

/// Locate the direct ODS spreadsheet host and calculation-settings child.
///
/// This standalone path intentionally keeps the historical inline event loop
/// for latency parity on non-fused callers (settings edits); the fused open
/// parse drives the equivalent [`LocateHandler`] instead.
pub(crate) fn locate(xml: &str) -> Result<Location> {
    if xml.len() > MAX_XML_BYTES {
        return Err(Error::InvalidFormat(
            "ODS calculation-settings source exceeds the size limit".to_string(),
        ));
    }

    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    let mut stack = Vec::<OpenElement>::new();
    let mut spreadsheet = None;
    let mut calculation = None;
    let mut phase = RootPhase::Prolog;
    let mut events = 0usize;
    let mut opaque = false;

    loop {
        events = events
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("XML event count overflow".to_string()))?;
        if events > MAX_EVENTS {
            return Err(Error::InvalidFormat(
                "ODS calculation-settings source exceeds the event limit".to_string(),
            ));
        }

        let event_start = position(&reader)?;
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid ODS content.xml: {error}")))?;
        let namespace = namespace_kind(&namespace);
        let event_end = position(&reader)?;

        match event {
            Event::Start(element) => {
                if stack.is_empty() {
                    if phase != RootPhase::Prolog {
                        return Err(Error::InvalidFormat(
                            "ODS content.xml has more than one root element".to_string(),
                        ));
                    }
                    phase = RootPhase::Open;
                }
                if stack.len() >= MAX_DEPTH {
                    return Err(Error::InvalidFormat(
                        "ODS calculation-settings source exceeds the nesting limit".to_string(),
                    ));
                }
                let parent = stack.last().map(|open| open.kind);
                let kind = classify(parent, namespace, element.local_name().as_ref());
                match calculation_member(
                    kind,
                    parent,
                    namespace,
                    element.local_name().as_ref(),
                    stack.iter().any(|open| open.kind == Kind::Calculation),
                ) {
                    CalculationMember::Owned => validate_attributes(&element, reader.resolver())?,
                    CalculationMember::Unknown => opaque = true,
                    CalculationMember::Outside => {},
                }
                let qname = qualified_name(&element, kind)?;
                stack.push(OpenElement {
                    kind,
                    start: event_start,
                    tag_end: event_end,
                    qname,
                });
            },
            Event::Empty(element) => {
                if stack.is_empty() {
                    if phase != RootPhase::Prolog {
                        return Err(Error::InvalidFormat(
                            "ODS content.xml has more than one root element".to_string(),
                        ));
                    }
                    phase = RootPhase::Closed;
                }
                if stack.len() >= MAX_DEPTH {
                    return Err(Error::InvalidFormat(
                        "ODS calculation-settings source exceeds the nesting limit".to_string(),
                    ));
                }
                let parent = stack.last().map(|open| open.kind);
                let kind = classify(parent, namespace, element.local_name().as_ref());
                match calculation_member(
                    kind,
                    parent,
                    namespace,
                    element.local_name().as_ref(),
                    stack.iter().any(|open| open.kind == Kind::Calculation),
                ) {
                    CalculationMember::Owned => validate_attributes(&element, reader.resolver())?,
                    CalculationMember::Unknown => opaque = true,
                    CalculationMember::Outside => {},
                }
                let qname = qualified_name(&element, kind)?;
                let span = Span {
                    start: event_start,
                    tag_end: event_end,
                    end: event_end,
                    empty: true,
                    qname,
                };
                record(kind, span, &mut spreadsheet, &mut calculation)?;
            },
            Event::End(_) => {
                let open = stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("unbalanced ODS content.xml elements".to_string())
                })?;
                let span = Span {
                    start: open.start,
                    tag_end: open.tag_end,
                    end: event_end,
                    empty: false,
                    qname: open.qname,
                };
                record(open.kind, span, &mut spreadsheet, &mut calculation)?;
                if stack.is_empty() {
                    phase = RootPhase::Closed;
                }
            },
            Event::Comment(_) | Event::PI(_)
                if stack.iter().any(|open| open.kind == Kind::Calculation) =>
            {
                opaque = true;
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }

    let complete = match phase {
        RootPhase::Prolog | RootPhase::Open => false,
        RootPhase::Closed => stack.is_empty(),
    };
    if !complete {
        return Err(Error::InvalidFormat(
            "incomplete ODS content.xml document".to_string(),
        ));
    }
    let spreadsheet = spreadsheet.ok_or_else(|| {
        Error::InvalidFormat("ODS content.xml has no office:spreadsheet host".to_string())
    })?;
    Ok(Location {
        spreadsheet,
        calculation,
        opaque,
    })
}

/// Streaming event handler holding the [`locate`] scan state.
///
/// The fused open parse ([`crate::open_parse`]) drives one shared tokenizer
/// through this handler, while [`locate`] keeps its historical inline loop
/// for latency parity on non-fused callers; both apply the same checks,
/// limits, and error messages at the same events.
#[derive(Debug, Default)]
pub(crate) struct LocateHandler {
    stack: Vec<OpenElement>,
    spreadsheet: Option<Span>,
    calculation: Option<Span>,
    phase: RootPhase,
    events: usize,
    opaque: bool,
}

impl LocateHandler {
    /// Process one resolved event at byte positions `pos_before`/`pos_after`.
    ///
    /// `namespace` is the caller-classified resolution of the event's
    /// namespace; the resolved value borrows the reader mutably, so callers
    /// classify it immediately after the read exactly as the historical loop
    /// body did.
    pub(crate) fn on_event(
        &mut self,
        namespace: NamespaceKind,
        event: &Event<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        pos_before: u64,
        pos_after: u64,
    ) -> Result<()> {
        let _ = decoder;
        self.events = self
            .events
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("XML event count overflow".to_string()))?;
        if self.events > MAX_EVENTS {
            return Err(Error::InvalidFormat(
                "ODS calculation-settings source exceeds the event limit".to_string(),
            ));
        }

        let event_start = position_from(pos_before)?;
        let event_end = position_from(pos_after)?;

        match event {
            Event::Start(element) => {
                if self.stack.is_empty() {
                    if self.phase != RootPhase::Prolog {
                        return Err(Error::InvalidFormat(
                            "ODS content.xml has more than one root element".to_string(),
                        ));
                    }
                    self.phase = RootPhase::Open;
                }
                if self.stack.len() >= MAX_DEPTH {
                    return Err(Error::InvalidFormat(
                        "ODS calculation-settings source exceeds the nesting limit".to_string(),
                    ));
                }
                let parent = self.stack.last().map(|open| open.kind);
                let kind = classify(parent, namespace, element.local_name().as_ref());
                match calculation_member(
                    kind,
                    parent,
                    namespace,
                    element.local_name().as_ref(),
                    self.stack.iter().any(|open| open.kind == Kind::Calculation),
                ) {
                    CalculationMember::Owned => validate_attributes(element, resolver)?,
                    CalculationMember::Unknown => self.opaque = true,
                    CalculationMember::Outside => {},
                }
                let qname = qualified_name(element, kind)?;
                self.stack.push(OpenElement {
                    kind,
                    start: event_start,
                    tag_end: event_end,
                    qname,
                });
            },
            Event::Empty(element) => {
                if self.stack.is_empty() {
                    if self.phase != RootPhase::Prolog {
                        return Err(Error::InvalidFormat(
                            "ODS content.xml has more than one root element".to_string(),
                        ));
                    }
                    self.phase = RootPhase::Closed;
                }
                if self.stack.len() >= MAX_DEPTH {
                    return Err(Error::InvalidFormat(
                        "ODS calculation-settings source exceeds the nesting limit".to_string(),
                    ));
                }
                let parent = self.stack.last().map(|open| open.kind);
                let kind = classify(parent, namespace, element.local_name().as_ref());
                match calculation_member(
                    kind,
                    parent,
                    namespace,
                    element.local_name().as_ref(),
                    self.stack.iter().any(|open| open.kind == Kind::Calculation),
                ) {
                    CalculationMember::Owned => validate_attributes(element, resolver)?,
                    CalculationMember::Unknown => self.opaque = true,
                    CalculationMember::Outside => {},
                }
                // Empty column declarations can dominate a sheet. After the
                // checks above, only these two hosts have spans to record.
                if !matches!(kind, Kind::Workbook | Kind::Calculation) {
                    return Ok(());
                }
                let qname = qualified_name(element, kind)?;
                let span = Span {
                    start: event_start,
                    tag_end: event_end,
                    end: event_end,
                    empty: true,
                    qname,
                };
                record(kind, span, &mut self.spreadsheet, &mut self.calculation)?;
            },
            Event::End(_) => {
                let open = self.stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("unbalanced ODS content.xml elements".to_string())
                })?;
                let span = Span {
                    start: open.start,
                    tag_end: open.tag_end,
                    end: event_end,
                    empty: false,
                    qname: open.qname,
                };
                record(
                    open.kind,
                    span,
                    &mut self.spreadsheet,
                    &mut self.calculation,
                )?;
                if self.stack.is_empty() {
                    self.phase = RootPhase::Closed;
                }
            },
            Event::Comment(_) | Event::PI(_)
                if self.stack.iter().any(|open| open.kind == Kind::Calculation) =>
            {
                self.opaque = true;
            },
            Event::Eof => {},
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_) => {},
        }
        Ok(())
    }

    /// Validate the end-of-document state and build the located spans.
    pub(crate) fn finish(self) -> Result<Location> {
        let complete = match self.phase {
            RootPhase::Prolog | RootPhase::Open => false,
            RootPhase::Closed => self.stack.is_empty(),
        };
        if !complete {
            return Err(Error::InvalidFormat(
                "incomplete ODS content.xml document".to_string(),
            ));
        }
        let spreadsheet = self.spreadsheet.ok_or_else(|| {
            Error::InvalidFormat("ODS content.xml has no office:spreadsheet host".to_string())
        })?;
        Ok(Location {
            spreadsheet,
            calculation: self.calculation,
            opaque: self.opaque,
        })
    }
}

/// Materialize the qualified element name only for spans that `record`
/// keeps (`Spreadsheet` and `Calculation`); every other element's name is
/// constructed and dropped, so per-element allocation is wasted work.  The
/// source is a `&str` and element names are subslices delimited by ASCII
/// markup bytes, so a name is always valid UTF-8 and the conversion error
/// is unreachable for non-recorded kinds — removing it there changes no
/// observable error behavior.
fn qualified_name(element: &quick_xml::events::BytesStart<'_>, kind: Kind) -> Result<String> {
    if matches!(kind, Kind::Workbook | Kind::Calculation) {
        String::from_utf8(element.name().as_ref().to_vec()).map_err(|_error| {
            Error::InvalidFormat("ODS XML element name is not valid UTF-8".to_string())
        })
    } else {
        Ok(String::new())
    }
}

/// How an element relates to the owned calculation-settings subtree.
enum CalculationMember {
    /// The settings element or one of its typed children, whose attributes
    /// must all be owned for an edit to be lossless.
    Owned,
    /// An unknown child (or its descendant) that the semantic parse skips;
    /// its presence makes the span opaque so a
    /// rewrite refuses instead of dropping it.
    Unknown,
    /// Outside the calculation-settings subtree.
    Outside,
}

fn calculation_member(
    kind: Kind,
    parent: Option<Kind>,
    namespace: NamespaceKind,
    local: &[u8],
    inside_calculation: bool,
) -> CalculationMember {
    if kind == Kind::Calculation {
        CalculationMember::Owned
    } else if !inside_calculation {
        CalculationMember::Outside
    } else if parent == Some(Kind::Calculation)
        && namespace == NamespaceKind::Table
        && matches!(local, b"null-date" | b"iteration")
    {
        CalculationMember::Owned
    } else {
        CalculationMember::Unknown
    }
}

fn classify(parent: Option<Kind>, namespace: NamespaceKind, local: &[u8]) -> Kind {
    if parent.is_none() && is_element(namespace, NamespaceKind::Office, local, b"document-content")
    {
        Kind::Document
    } else if parent == Some(Kind::Document)
        && is_element(namespace, NamespaceKind::Office, local, b"body")
    {
        Kind::Body
    } else if parent == Some(Kind::Body)
        && is_element(namespace, NamespaceKind::Office, local, b"spreadsheet")
    {
        Kind::Workbook
    } else if parent == Some(Kind::Workbook)
        && is_element(
            namespace,
            NamespaceKind::Table,
            local,
            b"calculation-settings",
        )
    {
        Kind::Calculation
    } else {
        Kind::Other
    }
}

fn record(
    kind: Kind,
    span: Span,
    spreadsheet: &mut Option<Span>,
    calculation: &mut Option<Span>,
) -> Result<()> {
    match kind {
        Kind::Workbook => {
            if spreadsheet.is_some() {
                return Err(Error::InvalidFormat(
                    "ODS content.xml has more than one office:spreadsheet host".to_string(),
                ));
            }
            *spreadsheet = Some(span);
        },
        Kind::Calculation => {
            if calculation.is_some() {
                return Err(Error::InvalidFormat(
                    "ODS content.xml has duplicate table:calculation-settings".to_string(),
                ));
            }
            *calculation = Some(span);
        },
        Kind::Document | Kind::Body | Kind::Other => {},
    }
    Ok(())
}

/// Replace only the owned calculation-settings element, or insert/remove it
/// as a direct child of the spreadsheet host.
pub(crate) fn replace(
    source: &str,
    location: &Location,
    settings: Option<&Settings>,
) -> Result<String> {
    if location.opaque && settings.is_some() {
        return Err(Error::InvalidFormat(
            "ODS calculation-settings contains opaque markup that cannot be safely rewritten"
                .to_string(),
        ));
    }
    let fragment = settings.map(render).transpose()?;
    if let Some(calculation) = &location.calculation {
        return splice(
            source,
            calculation.start,
            calculation.end,
            fragment.as_deref().unwrap_or_default(),
        );
    }
    let Some(fragment) = fragment else {
        return Ok(source.to_owned());
    };
    let spreadsheet = &location.spreadsheet;
    if spreadsheet.empty {
        let opening = source
            .get(spreadsheet.start..spreadsheet.tag_end)
            .ok_or_else(|| Error::InvalidFormat("invalid spreadsheet XML span".to_string()))?;
        let opening = opening.strip_suffix("/>").ok_or_else(|| {
            Error::InvalidFormat("empty spreadsheet XML span has no close token".to_string())
        })?;
        let mut expanded = String::with_capacity(opening.len() + fragment.len() + 32);
        expanded.push_str(opening);
        expanded.push('>');
        expanded.push_str(&fragment);
        expanded.push_str("</");
        expanded.push_str(&spreadsheet.qname);
        expanded.push('>');
        splice(source, spreadsheet.start, spreadsheet.end, &expanded)
    } else {
        splice(source, spreadsheet.tag_end, spreadsheet.tag_end, &fragment)
    }
}

fn render(settings: &Settings) -> Result<String> {
    let mut output = String::new();
    write(&mut output, Some(settings))?;
    // The shared writer intentionally emits a compact semantic fragment.  A
    // local declaration makes the fragment valid even when the source uses a
    // different table prefix or has no inherited `table` binding.
    const START: &str = "<table:calculation-settings";
    let declaration = format!(
        " xmlns:table=\"{}\"",
        String::from_utf8_lossy(TABLE_NAMESPACE)
    );
    let position = START.len();
    if !output.starts_with(START) || output.len() < position {
        return Err(Error::InvalidFormat(
            "shared calculation writer emitted an unexpected root".to_string(),
        ));
    }
    output.insert_str(position, &declaration);
    Ok(output)
}

fn splice(source: &str, start: usize, end: usize, replacement: &str) -> Result<String> {
    if start > end
        || end > source.len()
        || !source.is_char_boundary(start)
        || !source.is_char_boundary(end)
    {
        return Err(Error::InvalidFormat(
            "invalid ODS calculation-settings XML span".to_string(),
        ));
    }
    let mut output = String::with_capacity(source.len() - (end - start) + replacement.len());
    output.push_str(&source[..start]);
    output.push_str(replacement);
    output.push_str(&source[end..]);
    Ok(output)
}

fn position(reader: &NsReader<&[u8]>) -> Result<usize> {
    usize::try_from(reader.buffer_position())
        .map_err(|_error| Error::InvalidFormat("ODS XML position overflows usize".to_string()))
}

fn position_from(raw: u64) -> Result<usize> {
    usize::try_from(raw)
        .map_err(|_error| Error::InvalidFormat("ODS XML position overflows usize".to_string()))
}

fn is_element(
    namespace: NamespaceKind,
    expected_namespace: NamespaceKind,
    local: &[u8],
    expected_local: &[u8],
) -> bool {
    namespace == expected_namespace && local == expected_local
}

fn validate_attributes(
    element: &quick_xml::events::BytesStart<'_>,
    resolver: &NamespaceResolver,
) -> Result<()> {
    let local = element.local_name();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!(
                "invalid ODS calculation-settings attribute: {error}"
            ))
        })?;
        if attribute.value.len() > 64 * 1024 {
            return Err(Error::InvalidFormat(
                "ODS calculation-settings attribute exceeds the size limit".to_string(),
            ));
        }
        let key = attribute.key.as_ref();
        if key == b"xmlns"
            || attribute
                .key
                .prefix()
                .is_some_and(|prefix| prefix.as_ref() == b"xmlns")
        {
            continue;
        }
        let (namespace, name) = resolver.resolve_attribute(attribute.key);
        let allowed = matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == *TABLE_NAMESPACE)
            && allowed_attribute(local.as_ref(), name.as_ref());
        if !allowed {
            return Err(Error::InvalidFormat(
                "ODS calculation-settings contains an unknown attribute; refusing lossy edit"
                    .to_string(),
            ));
        }
    }
    Ok(())
}

fn allowed_attribute(element: &[u8], attribute: &[u8]) -> bool {
    match element {
        b"calculation-settings" => matches!(
            attribute,
            b"case-sensitive"
                | b"precision-as-shown"
                | b"search-criteria-must-apply-to-whole-cell"
                | b"automatic-find-labels"
                | b"use-regular-expressions"
                | b"use-wildcards"
                | b"null-year"
        ),
        b"null-date" => matches!(attribute, b"value-type" | b"date-value"),
        b"iteration" => matches!(attribute, b"status" | b"steps" | b"maximum-difference"),
        _ => false,
    }
}

pub(crate) fn namespace_kind(namespace: &ResolveResult<'_>) -> NamespaceKind {
    match namespace {
        ResolveResult::Bound(Namespace(uri)) if *uri == OFFICE_NAMESPACE => NamespaceKind::Office,
        ResolveResult::Bound(Namespace(uri)) if *uri == TABLE_NAMESPACE => NamespaceKind::Table,
        ResolveResult::Unbound | ResolveResult::Bound(_) | ResolveResult::Unknown(_) => {
            NamespaceKind::Other
        },
    }
}
