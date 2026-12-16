//! Bounded MIME, flat-document, and XML-part codecs for the generic owner.

use super::Family;
use super::flat::FlatMutationBudget;
use crate::constants;
use crate::core::{ResolvedReader, XmlStreamLimits};
use litchi_core::{Error, ExecutionContext, ExecutionError, ExecutionLease, Resource, Result};
use quick_xml::events::Event;

pub(super) fn validate_flat_document_with_context(
    xml: &str,
    family: Family,
    context: &ExecutionContext,
    xml_limits: XmlStreamLimits,
) -> Result<()> {
    validate_flat_document_inner(xml, family, EventBudget::Context(context), xml_limits)
}

// A new, private context has no competing users. Amortize its atomic
// charges over a block of events and return unused capacity on every exit.
// Caller-supplied contexts continue to charge exactly one event at a time.
pub(super) fn validate_flat_document_with_private_context(
    xml: &str,
    family: Family,
    context: &ExecutionContext,
    xml_limits: XmlStreamLimits,
) -> Result<()> {
    let budget = EventBudget::Private {
        context,
        work: context.lease(Resource::Work, 256),
        objects: context.lease(Resource::Objects, 256),
    };
    validate_flat_document_inner(xml, family, budget, xml_limits)
}

pub(super) fn validate_flat_document_with_budget(
    xml: &str,
    family: Family,
    budget: &FlatMutationBudget,
    xml_limits: XmlStreamLimits,
) -> Result<()> {
    validate_flat_document_inner(xml, family, EventBudget::Mutation(budget), xml_limits)
}

enum EventBudget<'a> {
    Context(&'a ExecutionContext),
    Private {
        context: &'a ExecutionContext,
        work: ExecutionLease,
        objects: ExecutionLease,
    },
    Mutation(&'a FlatMutationBudget),
}

impl EventBudget<'_> {
    fn event(&mut self, depth: usize, maximum_depth: &mut usize) -> Result<()> {
        match self {
            Self::Context(context) => {
                context.check().map_err(map_execution_error)?;
                context
                    .consume(Resource::Work, 1)
                    .map_err(map_execution_error)?;
                context
                    .consume(Resource::Objects, 1)
                    .map_err(map_execution_error)?;
                Self::observe_context_depth(context, depth, maximum_depth)
            },
            Self::Private {
                context,
                work,
                objects,
            } => {
                work.consume(1).map_err(map_execution_error)?;
                objects.consume(1).map_err(map_execution_error)?;
                Self::observe_context_depth(context, depth, maximum_depth)
            },
            Self::Mutation(budget) => budget.event(depth),
        }
    }

    fn observe(&self, depth: usize, maximum_depth: &mut usize) -> Result<()> {
        match self {
            Self::Context(context) | Self::Private { context, .. } => {
                Self::observe_context_depth(context, depth, maximum_depth)
            },
            Self::Mutation(budget) => budget.observe_depth(depth),
        }
    }

    fn observe_context_depth(
        context: &ExecutionContext,
        depth: usize,
        maximum_depth: &mut usize,
    ) -> Result<()> {
        if depth <= *maximum_depth {
            return Ok(());
        }
        context.check().map_err(map_execution_error)?;
        context
            .consume(
                Resource::Depth,
                u64::try_from(depth - *maximum_depth).map_err(|_| {
                    Error::InvalidFormat(
                        "flat OpenDocument XML depth exceeds platform limits".into(),
                    )
                })?,
            )
            .map_err(map_execution_error)?;
        *maximum_depth = depth;
        Ok(())
    }
}

/// Where flat-document validation stands relative to `office:document`.
///
/// ```text
/// Prolog --office:document start tag--> Open
/// Open   --root end tag--> Closed
/// Closed --start tag--> error (one office:document root)
/// Prolog | Closed --non-whitespace text, CDATA or entity reference--> error
/// ```
///
/// An empty element at depth zero is refused in every phase; every other
/// event is accepted in every phase. The end of input is accepted only in
/// `Closed`.
#[derive(Clone, Copy, PartialEq, Eq)]
enum RootPhase {
    Prolog,
    Open,
    Closed,
}

fn validate_flat_document_inner(
    xml: &str,
    family: Family,
    mut event_budget: EventBudget<'_>,
    mut xml_limits: XmlStreamLimits,
) -> Result<()> {
    const OFFICE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";

    // The format checker has fixed structural ceilings in addition to the
    // caller's retained policy.  Intersect only those invariants; a caller's
    // stricter profile remains authoritative for every raw event dimension.
    xml_limits = XmlStreamLimits::new(
        xml_limits
            .max_bytes()
            .min(super::flat::HARD_MAX_FLAT_DOCUMENT_BYTES),
        xml_limits.max_depth().min(4_096),
        xml_limits.max_events().min(4_000_000),
        xml_limits.max_attributes().min(1_000_000),
        xml_limits.max_token_bytes().min(64 * 1024 * 1024),
    )?
    .namespace_limits(
        xml_limits.max_namespace_scope_depth().min(4_096),
        xml_limits.max_namespace_declarations().min(256),
        xml_limits.max_namespace_bindings().min(256 * 1_024),
        xml_limits.max_namespace_bytes().min(16 * 1024 * 1024),
        xml_limits.max_namespace_prefix_bytes().min(64 * 1024),
        xml_limits.max_namespace_uri_bytes().min(64 * 1024),
    )?;
    let mut reader = ResolvedReader::from_xml(xml, xml_limits)?;
    let mut depth = 0usize;
    let mut phase = RootPhase::Prolog;
    let mut body_seen = false;
    let mut family_body_seen = false;
    let mut maximum_depth = 0usize;
    let expected_body = match family {
        Family::Text => b"text".as_slice(),
        Family::Spreadsheet => b"spreadsheet".as_slice(),
        Family::Presentation => b"presentation".as_slice(),
        Family::Drawing => b"drawing".as_slice(),
        Family::Chart => b"chart".as_slice(),
        Family::Formula => b"formula".as_slice(),
        Family::Image => b"image".as_slice(),
        Family::Master | Family::Web | Family::Database => {
            unreachable!()
        },
    };
    loop {
        event_budget.event(depth, &mut maximum_depth)?;
        // Scope tracking and XML limits apply to every token. Only start
        // and empty tags need their namespace resolved for validation.
        let event = reader.read_event().map_err(|error| {
            crate::core::map_resolved_reader_error(error, "invalid flat OpenDocument XML")
        })?;
        match event {
            Event::Start(element) => {
                let is_office = crate::elements::xml::normalized_namespace_matches(
                    &reader.resolver().resolve_element(element.name()).0,
                    OFFICE_NAMESPACE,
                    "flat OpenDocument",
                )?;
                if depth == 0 {
                    if phase != RootPhase::Prolog
                        || !is_office
                        || element.local_name().as_ref() != b"document"
                    {
                        return Err(Error::InvalidFormat(
                            "flat OpenDocument must contain one office:document root".to_string(),
                        ));
                    }
                    phase = RootPhase::Open;
                } else if depth == 1 && is_office && element.local_name().as_ref() == b"body" {
                    body_seen = true;
                } else if depth == 2 && is_office && element.local_name().as_ref() == expected_body
                {
                    family_body_seen = true;
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("flat OpenDocument nesting overflow".to_string())
                })?;
                event_budget.observe(depth, &mut maximum_depth)?;
            },
            Event::Empty(element) => {
                let is_office = crate::elements::xml::normalized_namespace_matches(
                    &reader.resolver().resolve_element(element.name()).0,
                    OFFICE_NAMESPACE,
                    "flat OpenDocument",
                )?;
                if depth == 0 {
                    return Err(Error::InvalidFormat(
                        "flat OpenDocument root cannot be empty".to_string(),
                    ));
                }
                event_budget.observe(depth + 1, &mut maximum_depth)?;
                if depth == 1 && is_office && element.local_name().as_ref() == b"body" {
                    body_seen = true;
                } else if depth == 2 && is_office && element.local_name().as_ref() == expected_body
                {
                    family_body_seen = true;
                }
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("unexpected flat OpenDocument closing tag".to_string())
                })?;
                if depth == 0 {
                    phase = RootPhase::Closed;
                }
            },
            Event::Text(text) if depth == 0 && !text.iter().all(u8::is_ascii_whitespace) => {
                return Err(Error::InvalidFormat(
                    "text is not allowed outside the flat OpenDocument root".to_string(),
                ));
            },
            Event::CData(_) | Event::GeneralRef(_) if depth == 0 => {
                return Err(Error::InvalidFormat(
                    "content is not allowed outside the flat OpenDocument root".to_string(),
                ));
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let root_complete = match phase {
        RootPhase::Prolog | RootPhase::Open => false,
        RootPhase::Closed => true,
    };
    if !root_complete || depth != 0 || !body_seen || !family_body_seen {
        return Err(Error::InvalidFormat(
            "flat OpenDocument is missing its complete family-specific body".to_string(),
        ));
    }
    Ok(())
}

fn map_execution_error(error: ExecutionError) -> Error {
    match error {
        ExecutionError::ResourceLimit(limit) => Error::ResourceLimit(limit),
        ExecutionError::Cancelled => Error::Other("flat OpenDocument operation cancelled".into()),
        other => Error::Other(format!("flat OpenDocument execution failed: {other}")),
    }
}

pub(super) fn decode_xml_part(bytes: Vec<u8>, path: &str) -> Result<String> {
    String::from_utf8(bytes)
        .map_err(|_error| Error::InvalidFormat(format!("invalid UTF-8 in {path}")))
}

pub(super) fn classify_mimetype(mimetype: &str) -> Option<(Family, bool)> {
    Some(match mimetype {
        constants::ODF_TEXT => (Family::Text, false),
        constants::ODF_TEXT_TEMPLATE => (Family::Text, true),
        constants::ODF_SPREADSHEET => (Family::Spreadsheet, false),
        constants::ODF_SPREADSHEET_TEMPLATE => (Family::Spreadsheet, true),
        constants::ODF_PRESENTATION => (Family::Presentation, false),
        constants::ODF_PRESENTATION_TEMPLATE => (Family::Presentation, true),
        constants::ODF_DRAWING => (Family::Drawing, false),
        constants::ODF_DRAWING_TEMPLATE => (Family::Drawing, true),
        constants::ODF_CHART => (Family::Chart, false),
        constants::ODF_CHART_TEMPLATE => (Family::Chart, true),
        constants::ODF_FORMULA => (Family::Formula, false),
        constants::ODF_FORMULA_TEMPLATE => (Family::Formula, true),
        constants::ODF_IMAGE => (Family::Image, false),
        constants::ODF_IMAGE_TEMPLATE => (Family::Image, true),
        constants::ODF_MASTER => (Family::Master, false),
        constants::ODF_MASTER_TEMPLATE => (Family::Master, true),
        constants::ODF_WEB => (Family::Web, true),
        constants::ODF_DATABASE => (Family::Database, false),
        _ => return None,
    })
}
