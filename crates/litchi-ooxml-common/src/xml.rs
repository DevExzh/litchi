//! Shared, namespace-aware OOXML decoding helpers.

use litchi_core::xml::ReaderOrigin;
use quick_xml::XmlVersion;
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::name::{Namespace, QName, ResolveResult};
use quick_xml::reader::Reader;
use thiserror::Error;

use crate::binding_tracker::{BindingTracker, BindingTrackerError};
use crate::xml::attributes::BytesStartExt as _;

pub mod attributes;
#[doc(hidden)]
pub mod prefix;
/// Namespace-aware readers sharing the OPC declaration decoder.
pub use litchi_opc::xml_namespace as namespace;
/// Namespace-aware, bounded surgery for local sheet-name dependencies.
pub mod sheet_name;

/// Return whether a value follows the XML 1.0 Fifth Edition `NCName` grammar.
///
/// Relationship IDs and namespace prefixes use this Unicode-aware grammar;
/// ASCII-only approximations reject valid producer documents.
pub use crate::xml_name::is_ncname;

/// Result of a shared OOXML decoding operation.
pub type Result<T> = std::result::Result<T, XmlError>;

/// Failure to decode or structurally scan shared OOXML markup.
#[derive(Debug, Clone, PartialEq, Eq, Error)]
#[non_exhaustive]
pub enum XmlError {
    /// The XML stream is not well formed or contains an invalid encoded value.
    #[error("malformed OOXML markup: {0}")]
    Malformed(String),
    /// The XML is well formed but violates a required OOXML invariant.
    #[error("invalid OOXML structure: {0}")]
    Invalid(String),
}

/// Transitional `DrawingML` main namespace.
pub const DRAWINGML_NAMESPACE: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
/// Strict `DrawingML` main namespace.
pub const STRICT_DRAWINGML_NAMESPACE: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
/// Transitional `DrawingML` chart namespace.
pub const DRAWINGML_CHART_NAMESPACE: &[u8] =
    b"http://schemas.openxmlformats.org/drawingml/2006/chart";
/// Strict `DrawingML` chart namespace.
pub const STRICT_DRAWINGML_CHART_NAMESPACE: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/chart";
/// Transitional Office Math namespace URI.
pub const OMML_NAMESPACE_URI: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const OMML_NAMESPACE: &[u8] = OMML_NAMESPACE_URI.as_bytes();
const STRICT_OMML_NAMESPACE: &[u8] = b"http://purl.oclc.org/ooxml/officeDocument/math";
const MAX_OMML_SCAN_DEPTH: usize = 128;
const MAX_OMML_SCAN_NODES: usize = 1_000_000;

fn map_binding_error(error: BindingTrackerError) -> XmlError {
    match error {
        BindingTrackerError::Namespace(error) => XmlError::Malformed(error),
        BindingTrackerError::DepthOverflow => XmlError::Invalid(error.to_string()),
    }
}

/// Decode a numeric or predefined XML entity reference.
/// # Errors
///
/// Returns an error when input violates OOXML constraints, exceeds a configured
/// bound, or an underlying XML or package operation fails.
pub fn decode_xml_reference(reference: &BytesRef<'_>) -> Result<String> {
    if let Some(character) = reference
        .resolve_char_ref()
        .map_err(|error| XmlError::Malformed(error.to_string()))?
    {
        return Ok(character.to_string());
    }
    let name = reference
        .decode()
        .map_err(|error| XmlError::Malformed(error.to_string()))?;
    match name.as_ref() {
        "amp" => Ok("&".to_string()),
        "lt" => Ok("<".to_string()),
        "gt" => Ok(">".to_string()),
        "quot" => Ok("\"".to_string()),
        "apos" => Ok("'".to_string()),
        _ => Err(XmlError::Invalid(format!(
            "unsupported XML entity reference '&{name};'"
        ))),
    }
}

#[must_use]
pub fn is_drawingml_name(
    namespace: &ResolveResult<'_>,
    name: QName<'_>,
    local_name: &[u8],
) -> bool {
    name.local_name().as_ref() == local_name
        && matches!(
            namespace,
            ResolveResult::Bound(Namespace(value))
                if *value == DRAWINGML_NAMESPACE || *value == STRICT_DRAWINGML_NAMESPACE
        )
}

#[must_use]
pub fn is_drawingml_chart_name(
    namespace: &ResolveResult<'_>,
    name: QName<'_>,
    local_name: &[u8],
) -> bool {
    name.local_name().as_ref() == local_name
        && matches!(
            namespace,
            ResolveResult::Bound(Namespace(value))
                if *value == DRAWINGML_CHART_NAMESPACE
                    || *value == STRICT_DRAWINGML_CHART_NAMESPACE
        )
}

/// # Errors
///
/// Returns an error when input violates OOXML constraints, exceeds a configured
/// bound, or an underlying XML or package operation fails.
pub fn unqualified_attribute_value(
    element: &BytesStart<'_>,
    name: &[u8],
    decoder: Decoder,
) -> Result<Option<String>> {
    let mut value = None;
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|error| XmlError::Malformed(error.to_string()))?;
        if attribute.key.prefix().is_none() && attribute.key.local_name().as_ref() == name {
            if value.is_some() {
                return Err(XmlError::Invalid(format!(
                    "duplicate XML attribute '{}'",
                    String::from_utf8_lossy(name)
                )));
            }
            value = Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
                    .map_err(|error| XmlError::Malformed(error.to_string()))?
                    .into_owned(),
            );
        }
    }
    Ok(value)
}

/// Borrow one whitespace-collapsed XML Schema `token` atom.
///
/// XML Schema collapse recognizes only space, tab, carriage return, and line
/// feed. Returning a borrowed atom lets fixed-token parsers accept surrounding
/// schema whitespace without allocating; a value that collapses to zero or
/// multiple atoms returns `None`.
#[must_use]
pub fn xsd_token_atom(value: &str) -> Option<&str> {
    let mut atoms = value
        .split([' ', '\t', '\n', '\r'])
        .filter(|atom| !atom.is_empty());
    let atom = atoms.next()?;
    atoms.next().is_none().then_some(atom)
}

#[must_use]
pub fn is_omml_name(namespace: &ResolveResult<'_>, name: QName<'_>, local_name: &[u8]) -> bool {
    if name.local_name().as_ref() != local_name {
        return false;
    }
    match namespace {
        ResolveResult::Bound(Namespace(value)) => {
            *value == OMML_NAMESPACE || *value == STRICT_OMML_NAMESPACE
        },
        // Paragraphs and runs are often slices whose namespace declarations live on an
        // ancestor. Accept the conventional prefix only while it is unresolved; an explicit
        // foreign binding reaches the Bound branch and is rejected.
        ResolveResult::Unknown(prefix) => prefix.as_slice() == b"m",
        ResolveResult::Unbound => false,
    }
}

/// Locate exact `<oMath>` byte ranges in transitional or strict OMML XML.
///
/// Each range is a byte offset and length in `xml_bytes`, counting a leading
/// UTF-8 byte-order mark.
/// # Errors
///
/// Returns an error when input violates OOXML constraints, exceeds a configured
/// bound, or an underlying XML or package operation fails.
pub fn scan_omml_equation_ranges<E>(
    xml_bytes: &[u8],
    mut emit: impl FnMut(u32, u32) -> std::result::Result<(), E>,
) -> std::result::Result<(), E>
where
    E: From<XmlError>,
{
    enum ScanEvent {
        Start,
        NestedStart,
        Empty,
        End,
        Eof,
        Other,
    }

    let mut reader = Reader::from_reader(xml_bytes);
    // Emitted ranges are byte offsets into `xml_bytes`, whose leading
    // byte-order mark precedes reader position zero.
    let origin = ReaderOrigin::of(xml_bytes);
    let mut tracker = BindingTracker::new();
    let mut pending_pop = false;
    let mut capture: Option<(usize, usize)> = None;
    let mut depth = 0usize;
    let mut nodes = 0usize;

    loop {
        if pending_pop {
            tracker.pop();
            pending_pop = false;
        }
        let event_start = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| XmlError::Invalid("OMML offset does not fit usize".into()))?;
        let event = {
            let event = reader
                .read_event()
                .map_err(|error| XmlError::Malformed(error.to_string()))?;
            let namespace = match &event {
                Event::Start(element) => {
                    tracker.push(element).map_err(map_binding_error)?;
                    tracker.resolve_element(element.name()).0
                },
                Event::Empty(element) => {
                    tracker.push(element).map_err(map_binding_error)?;
                    pending_pop = true;
                    tracker.resolve_element(element.name()).0
                },
                Event::End(element) => {
                    pending_pop = true;
                    tracker.resolve_element(element.name()).0
                },
                _ => ResolveResult::Unbound,
            };
            match &event {
                Event::Start(_) => {
                    nodes = nodes.checked_add(1).ok_or_else(|| {
                        XmlError::Invalid("OMML element counter overflow".to_string())
                    })?;
                    if nodes > MAX_OMML_SCAN_NODES {
                        return Err(XmlError::Invalid(format!(
                            "OMML XML exceeds {MAX_OMML_SCAN_NODES} elements"
                        ))
                        .into());
                    }
                    depth = depth
                        .checked_add(1)
                        .ok_or_else(|| XmlError::Invalid("OMML nesting is too deep".to_string()))?;
                    if depth > MAX_OMML_SCAN_DEPTH {
                        return Err(XmlError::Invalid(format!(
                            "OMML nesting exceeds the {MAX_OMML_SCAN_DEPTH} depth limit"
                        ))
                        .into());
                    }
                },
                Event::Empty(_) => {
                    nodes = nodes.checked_add(1).ok_or_else(|| {
                        XmlError::Invalid("OMML element counter overflow".to_string())
                    })?;
                    if nodes > MAX_OMML_SCAN_NODES {
                        return Err(XmlError::Invalid(format!(
                            "OMML XML exceeds {MAX_OMML_SCAN_NODES} elements"
                        ))
                        .into());
                    }
                },
                Event::End(_) => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| XmlError::Invalid("invalid OMML nesting".to_string()))?;
                },
                _ => {},
            }
            match event {
                Event::Start(_) if capture.is_some() => ScanEvent::NestedStart,
                Event::Start(element) if is_omml_name(&namespace, element.name(), b"oMath") => {
                    ScanEvent::Start
                },
                Event::Empty(element)
                    if capture.is_none() && is_omml_name(&namespace, element.name(), b"oMath") =>
                {
                    ScanEvent::Empty
                },
                Event::End(_) if capture.is_some() => ScanEvent::End,
                Event::Eof => ScanEvent::Eof,
                Event::Start(_)
                | Event::End(_)
                | Event::Empty(_)
                | Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::DocType(_)
                | Event::GeneralRef(_) => ScanEvent::Other,
            }
        };
        let event_end = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| XmlError::Invalid("OMML offset does not fit usize".into()))?;

        match event {
            ScanEvent::Start => capture = Some((event_start, 1)),
            ScanEvent::NestedStart => {
                let Some((_, depth)) = capture.as_mut() else {
                    return Err(
                        XmlError::Invalid("missing captured OMML equation".to_string()).into(),
                    );
                };
                *depth = depth
                    .checked_add(1)
                    .ok_or_else(|| XmlError::Invalid("OMML nesting is too deep".to_string()))?;
            },
            ScanEvent::Empty => emit_omml_range(event_start, event_end, &mut emit)?,
            ScanEvent::End => {
                let Some((_, depth)) = capture.as_mut() else {
                    return Err(
                        XmlError::Invalid("missing captured OMML equation".to_string()).into(),
                    );
                };
                *depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| XmlError::Invalid("invalid OMML nesting".to_string()))?;
                if *depth == 0 {
                    let Some((start, _)) = capture.take() else {
                        return Err(
                            XmlError::Invalid("missing OMML equation range".to_string()).into()
                        );
                    };
                    emit_omml_range(start, event_end, &mut emit)?;
                }
            },
            ScanEvent::Eof if capture.is_some() || depth != 0 => {
                return Err(XmlError::Invalid("unterminated OMML equation".to_string()).into());
            },
            ScanEvent::Eof => break,
            ScanEvent::Other => {},
        }
    }
    Ok(())
}

fn emit_omml_range<E>(
    start: usize,
    end: usize,
    emit: &mut impl FnMut(u32, u32) -> std::result::Result<(), E>,
) -> std::result::Result<(), E>
where
    E: From<XmlError>,
{
    let length = end
        .checked_sub(start)
        .ok_or_else(|| XmlError::Invalid("invalid OMML equation range".to_string()))?;
    emit(
        u32::try_from(start)
            .map_err(|error| XmlError::Invalid(format!("OMML offset exceeds u32: {error}")))?,
        u32::try_from(length)
            .map_err(|error| XmlError::Invalid(format!("OMML length exceeds u32: {error}")))?,
    )
}

/// Copy exact OMML equation XML into the string-based public API representation.
/// # Errors
///
/// Returns an error when input violates OOXML constraints, exceeds a configured
/// bound, or an underlying XML or package operation fails.
pub fn extract_omml_equations(xml_bytes: &[u8]) -> Result<Vec<String>> {
    let mut equations = Vec::new();
    scan_omml_equation_ranges(xml_bytes, |start, length| {
        equations.push(omml_equation_xml(xml_bytes, start, length)?);
        Ok(())
    })?;
    Ok(equations)
}

/// # Errors
///
/// Returns an error when input violates OOXML constraints, exceeds a configured
/// bound, or an underlying XML or package operation fails.
pub fn omml_equation_xml(xml_bytes: &[u8], start: u32, length: u32) -> Result<String> {
    let start = usize::try_from(start)
        .map_err(|error| XmlError::Invalid(format!("OMML offset exceeds usize: {error}")))?;
    let end =
        start
            .checked_add(usize::try_from(length).map_err(|error| {
                XmlError::Invalid(format!("OMML length exceeds usize: {error}"))
            })?)
            .ok_or_else(|| XmlError::Invalid("OMML equation range overflows".to_string()))?;
    let equation = xml_bytes
        .get(start..end)
        .ok_or_else(|| XmlError::Invalid("invalid OMML equation range".to_string()))?;
    Ok(std::str::from_utf8(equation)
        .map_err(|error| XmlError::Invalid(format!("OMML equation is not UTF-8: {error}")))?
        .to_owned())
}

#[cfg(test)]
mod tests {
    use super::*;
    use quick_xml::Reader;
    use quick_xml::reader::NsReader;

    #[test]
    fn duplicate_unqualified_attributes_are_rejected() {
        let mut reader = Reader::from_str(r#"<node value="one" value="two"/>"#);
        let Event::Empty(element) = reader.read_event().expect("well-formed event") else {
            panic!("expected an empty element");
        };
        let error = unqualified_attribute_value(&element, b"value", reader.decoder())
            .expect_err("duplicate is invalid");
        assert!(matches!(
            error,
            XmlError::Malformed(_) | XmlError::Invalid(_)
        ));
    }

    #[test]
    fn ncname_accepts_unicode_and_rejects_colons_or_invalid_starts() {
        assert!(is_ncname("rId1"));
        assert!(is_ncname("关系一"));
        assert!(is_ncname("éclair.一"));
        assert!(!is_ncname(""));
        assert!(!is_ncname("1relationship"));
        assert!(!is_ncname("r:id"));
        assert!(!is_ncname("relationship id"));
    }

    #[test]
    fn xsd_token_atom_collapses_only_schema_whitespace_without_allocating() {
        assert_eq!(xsd_token_atom(" \t\r\nrect "), Some("rect"));
        assert_eq!(xsd_token_atom("rect"), Some("rect"));
        assert_eq!(xsd_token_atom("re ct"), None);
        assert_eq!(xsd_token_atom(" \t\r\n "), None);
        assert_eq!(xsd_token_atom("\u{000b}rect"), Some("\u{000b}rect"));
    }

    #[test]
    fn scans_exact_transitional_and_strict_omml_ranges() {
        let xml = concat!(
            r#"<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" "#,
            r#"xmlns:s="http://purl.oclc.org/ooxml/officeDocument/math">"#,
            r#"<m:oMath><m:r/></m:oMath><s:oMath/></root>"#
        );
        let mut ranges = Vec::new();
        scan_omml_equation_ranges::<XmlError>(xml.as_bytes(), |start, length| {
            ranges.push((start, length));
            Ok(())
        })
        .expect("valid equations");

        let equations = ranges
            .into_iter()
            .map(|(start, length)| omml_equation_xml(xml.as_bytes(), start, length))
            .collect::<Result<Vec<_>>>()
            .expect("valid ranges");
        assert_eq!(equations, ["<m:oMath><m:r/></m:oMath>", "<s:oMath/>"]);
    }

    #[test]
    fn rejects_unterminated_omml_without_emitting_partial_content() {
        let xml = br#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r>"#;
        let mut emitted = 0usize;
        let error = scan_omml_equation_ranges::<XmlError>(xml, |_, _| {
            emitted += 1;
            Ok(())
        })
        .expect_err("unterminated equation");
        assert!(matches!(
            error,
            XmlError::Malformed(_) | XmlError::Invalid(_)
        ));
        assert_eq!(emitted, 0);
    }

    fn scan_omml_equation_ranges_nsreader_oracle(
        xml_bytes: &[u8],
    ) -> std::result::Result<Vec<(u32, u32)>, XmlError> {
        enum ScanEvent {
            Start,
            NestedStart,
            Empty,
            End,
            Eof,
            Other,
        }

        let mut reader = NsReader::from_reader(xml_bytes);
        let origin = ReaderOrigin::of(xml_bytes);
        let mut capture: Option<(usize, usize)> = None;
        let mut ranges = Vec::new();
        let mut depth = 0usize;
        let mut nodes = 0usize;
        loop {
            let event_start = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| XmlError::Invalid("OMML offset does not fit usize".into()))?;
            let event = {
                let (namespace, event) = reader
                    .read_resolved_event()
                    .map_err(|error| XmlError::Malformed(error.to_string()))?;
                match &event {
                    Event::Start(_) => {
                        nodes = nodes.checked_add(1).ok_or_else(|| {
                            XmlError::Invalid("OMML element counter overflow".to_string())
                        })?;
                        if nodes > MAX_OMML_SCAN_NODES {
                            return Err(XmlError::Invalid(format!(
                                "OMML XML exceeds {MAX_OMML_SCAN_NODES} elements"
                            )));
                        }
                        depth = depth.checked_add(1).ok_or_else(|| {
                            XmlError::Invalid("OMML nesting is too deep".to_string())
                        })?;
                        if depth > MAX_OMML_SCAN_DEPTH {
                            return Err(XmlError::Invalid(format!(
                                "OMML nesting exceeds the {MAX_OMML_SCAN_DEPTH} depth limit"
                            )));
                        }
                    },
                    Event::Empty(_) => {
                        nodes = nodes.checked_add(1).ok_or_else(|| {
                            XmlError::Invalid("OMML element counter overflow".to_string())
                        })?;
                        if nodes > MAX_OMML_SCAN_NODES {
                            return Err(XmlError::Invalid(format!(
                                "OMML XML exceeds {MAX_OMML_SCAN_NODES} elements"
                            )));
                        }
                    },
                    Event::End(_) => {
                        depth = depth
                            .checked_sub(1)
                            .ok_or_else(|| XmlError::Invalid("invalid OMML nesting".to_string()))?;
                    },
                    _ => {},
                }
                match event {
                    Event::Start(_) if capture.is_some() => ScanEvent::NestedStart,
                    Event::Start(element) if is_omml_name(&namespace, element.name(), b"oMath") => {
                        ScanEvent::Start
                    },
                    Event::Empty(element)
                        if capture.is_none()
                            && is_omml_name(&namespace, element.name(), b"oMath") =>
                    {
                        ScanEvent::Empty
                    },
                    Event::End(_) if capture.is_some() => ScanEvent::End,
                    Event::Eof => ScanEvent::Eof,
                    _ => ScanEvent::Other,
                }
            };
            let event_end = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| XmlError::Invalid("OMML offset does not fit usize".into()))?;
            match event {
                ScanEvent::Start => capture = Some((event_start, 1)),
                ScanEvent::NestedStart => {
                    let Some((_, depth)) = capture.as_mut() else {
                        return Err(XmlError::Invalid(
                            "missing captured OMML equation".to_string(),
                        ));
                    };
                    *depth = depth
                        .checked_add(1)
                        .ok_or_else(|| XmlError::Invalid("OMML nesting is too deep".to_string()))?;
                },
                ScanEvent::Empty => ranges.push((
                    u32::try_from(event_start).map_err(|error| {
                        XmlError::Invalid(format!("OMML offset exceeds u32: {error}"))
                    })?,
                    u32::try_from(event_end - event_start).map_err(|error| {
                        XmlError::Invalid(format!("OMML length exceeds u32: {error}"))
                    })?,
                )),
                ScanEvent::End => {
                    let Some((_, depth)) = capture.as_mut() else {
                        return Err(XmlError::Invalid(
                            "missing captured OMML equation".to_string(),
                        ));
                    };
                    *depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| XmlError::Invalid("invalid OMML nesting".to_string()))?;
                    if *depth == 0 {
                        let Some((start, _)) = capture.take() else {
                            return Err(XmlError::Invalid(
                                "missing OMML equation range".to_string(),
                            ));
                        };
                        ranges.push((
                            u32::try_from(start).map_err(|error| {
                                XmlError::Invalid(format!("OMML offset exceeds u32: {error}"))
                            })?,
                            u32::try_from(event_end - start).map_err(|error| {
                                XmlError::Invalid(format!("OMML length exceeds u32: {error}"))
                            })?,
                        ));
                    }
                },
                ScanEvent::Eof if capture.is_some() || depth != 0 => {
                    return Err(XmlError::Invalid("unterminated OMML equation".to_string()));
                },
                ScanEvent::Eof => break,
                ScanEvent::Other => {},
            }
        }
        Ok(ranges)
    }

    fn scan_omml_equation_ranges_tracked(
        xml: &[u8],
    ) -> std::result::Result<Vec<(u32, u32)>, XmlError> {
        let mut ranges = Vec::new();
        scan_omml_equation_ranges::<XmlError>(xml, |start, length| {
            ranges.push((start, length));
            Ok(())
        })?;
        Ok(ranges)
    }

    fn assert_omml_tracker_parity(xml: &[u8]) {
        let tracked_ranges = scan_omml_equation_ranges_tracked(xml);
        let oracle = scan_omml_equation_ranges_nsreader_oracle(xml);
        match (tracked_ranges, oracle) {
            (Ok(tracked), Ok(oracle)) => assert_eq!(tracked, oracle),
            (Err(tracked), Err(oracle)) => assert_eq!(tracked.to_string(), oracle.to_string()),
            (tracked, oracle) => {
                panic!("tracker/oracle outcome mismatch: {tracked:?} vs {oracle:?}")
            },
        }
    }

    #[test]
    fn rejects_omml_structural_depth_over_bound() {
        let mut xml = String::from("<root>");
        xml.push_str(&"<node>".repeat(MAX_OMML_SCAN_DEPTH));
        xml.push_str(&"</node>".repeat(MAX_OMML_SCAN_DEPTH));
        xml.push_str("</root>");
        assert!(matches!(
            scan_omml_equation_ranges::<XmlError>(xml.as_bytes(), |_, _| Ok(())),
            Err(XmlError::Invalid(message)) if message.contains("depth limit")
        ));
    }

    #[test]
    fn omml_tracker_matches_nsreader_on_event_and_namespace_adversaries() {
        let xml_namespace = "http://www.w3.org/XML/1998/namespace";
        let xmlns_namespace = "http://www.w3.org/2000/xmlns/";
        let declaration_attributes = |count: usize| {
            (0..count)
                .map(|index| format!(r#"xmlns:n{index}="urn:n{index}""#))
                .collect::<Vec<_>>()
                .join(" ")
        };
        let fixtures = [
            format!(
                "<?xml version=\"1.0\"?><!-- before --><root xmlns:m=\"{}\"><![CDATA[ignored]]><m:oMath><!-- inside --><m:r><m:t>x</m:t></m:r></m:oMath><?after?> </root>",
                OMML_NAMESPACE_URI
            ),
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}" xmlns:q="urn:outer"><q:holder xmlns:q="urn:inner"><m:oMath><m:r/></m:oMath></q:holder></root>"#
            ),
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}"><m:oMath/><scope xmlns:m="urn:foreign"><m:oMath/></scope><m:oMath/></root>"#
            ),
            // A malformed attribute after the valid declaration is handled
            // by quick-xml's unchecked namespace scan as a silent stop.
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}" m:broken="unterminated><m:oMath/></root>"#
            ),
            // HTML-style malformed attributes are returned as an event; the
            // namespace scan must stop there and not invent later bindings.
            format!(r#"<root broken xmlns:m="{OMML_NAMESPACE_URI}"><m:oMath/></root>"#),
            format!(r#"<root broken= xmlns:m="{OMML_NAMESPACE_URI}"><m:oMath/></root>"#),
            format!(r#"<root xmlns:m="{OMML_NAMESPACE_URI}" broken><m:oMath/></root>"#),
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}" xmlns:xml="{xml_namespace}"><m:oMath/></root>"#
            ),
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}" xmlns:bad="{xmlns_namespace}"><m:oMath/></root>"#
            ),
            // The exact limit is inclusive: m plus 255 additional bindings.
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}" {}><m:oMath/></root>"#,
                declaration_attributes(255)
            ),
            // The declaration limit is checked in declaration order, even
            // though none of these prefixes are used by the equation.
            format!(
                r#"<root xmlns:m="{OMML_NAMESPACE_URI}" {}><m:oMath/></root>"#,
                declaration_attributes(256)
            ),
        ];
        for fixture in fixtures {
            assert_omml_tracker_parity(fixture.as_bytes());
        }
    }

    #[test]
    fn omml_namespace_scan_silently_stops_at_malformed_attributes() {
        for xml in [
            format!(r#"<root broken xmlns:m="{OMML_NAMESPACE_URI}"><m:oMath/></root>"#),
            format!(r#"<root broken= xmlns:m="{OMML_NAMESPACE_URI}"><m:oMath/></root>"#),
        ] {
            let mut reader = NsReader::from_reader(xml.as_bytes());
            assert!(matches!(
                reader.read_resolved_event(),
                Ok((_, Event::Start(_)))
            ));
            assert_omml_tracker_parity(xml.as_bytes());
        }
    }

    #[test]
    fn omml_tracker_preserves_malformed_token_and_unterminated_errors() {
        for fixture in [
            br#"<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r></root>"#.as_slice(),
            br#"<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath a="unterminated></root>"#.as_slice(),
        ] {
            assert_omml_tracker_parity(fixture);
        }
    }

    #[test]
    fn omml_tracker_preserves_explicit_structural_bounds() {
        let mut at_limit = String::from("<root>");
        at_limit.push_str(&"<node>".repeat(MAX_OMML_SCAN_DEPTH - 1));
        at_limit.push_str(&"</node>".repeat(MAX_OMML_SCAN_DEPTH - 1));
        at_limit.push_str("</root>");
        assert_omml_tracker_parity(at_limit.as_bytes());

        let mut too_deep = String::from("<root>");
        too_deep.push_str(&"<node>".repeat(MAX_OMML_SCAN_DEPTH));
        too_deep.push_str(&"</node>".repeat(MAX_OMML_SCAN_DEPTH));
        too_deep.push_str("</root>");
        assert_omml_tracker_parity(too_deep.as_bytes());
    }
}
