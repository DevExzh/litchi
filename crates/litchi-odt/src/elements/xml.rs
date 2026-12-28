use super::element::{Element, ElementBase, try_owned_string, try_prefixed_name};
use litchi_core::{Error, Result};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesRef, BytesStart};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

pub(crate) const OFFICE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";
pub(crate) const TEXT_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:text:1.0";
pub(crate) const DRAW_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
pub(crate) const STYLE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:style:1.0";
pub(crate) const NUMBER_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
pub(crate) const SCRIPT_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:script:1.0";
pub(crate) const XLINK_NAMESPACE: &[u8] = b"http://www.w3.org/1999/xlink";
pub(crate) const XML_NAMESPACE: &[u8] = b"http://www.w3.org/XML/1998/namespace";
pub(crate) const DC_NAMESPACE: &[u8] = b"http://purl.org/dc/elements/1.1/";
pub(crate) const META_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:meta:1.0";

const MAX_INLINE_TEXT_BYTES: usize = 64 * 1024 * 1024;
const MAX_SPACE_COUNT: usize = 1_000_000;

/// Smallest unsupported local name, with namespace as the tie breaker.
/// An empty namespace list checks all namespaces.
pub(crate) fn unexpected_attribute<'a>(
    attributes: &'a std::collections::HashMap<(String, String), String>,
    allowed: &[(&str, &str)],
    namespaces: &[&str],
) -> Option<&'a (String, String)> {
    attributes
        .keys()
        .filter(|(ns, name)| {
            (namespaces.is_empty() || namespaces.contains(&ns.as_str()))
                && !allowed.contains(&(ns.as_str(), name.as_str()))
        })
        .min_by_key(|(ns, name)| (name, ns))
}

pub(crate) fn is_bound(namespace: &ResolveResult<'_>, expected: &[u8]) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == expected)
}

/// Compare a namespace result produced by `ResolvedReader` with a canonical
/// URI without decoding it a second time.
///
/// `ResolvedReader` has already applied XML attribute-value normalization to
/// namespace declarations before adding them to its resolver.  Keeping this
/// helper separate from the legacy `litchi_odf_common::namespace` helpers is
/// deliberate: those helpers decode the lexical bytes returned by
/// `quick_xml::NsReader`, which would turn an already-normalized URI back into
/// an unnecessary allocation and could change the source-backed fast path.
pub(crate) fn normalized_namespace_matches(
    namespace: &ResolveResult<'_>,
    expected: &[u8],
    context: &str,
) -> Result<bool> {
    let Some(actual) = normalized_namespace_uri(namespace, context)? else {
        return Ok(false);
    };
    Ok(actual == expected)
}

/// Return the already-normalized URI from a `ResolvedReader` result.
pub(crate) fn normalized_namespace_uri<'borrow, 'namespace>(
    namespace: &'borrow ResolveResult<'namespace>,
    context: &str,
) -> Result<Option<&'borrow [u8]>>
where
    'namespace: 'borrow,
{
    match namespace {
        ResolveResult::Unbound => Ok(None),
        ResolveResult::Unknown(_) => Err(Error::InvalidFormat(format!(
            "{context}: the namespace prefix is not bound"
        ))),
        ResolveResult::Bound(Namespace(uri)) => {
            if uri.as_ref() == crate::namespace::XMLNS_DECLARATION_NAMESPACE.as_bytes() {
                return Err(Error::InvalidFormat(format!(
                    "{context}: the XMLNS namespace URI is reserved for namespace declarations"
                )));
            }
            Ok(Some(uri.as_ref()))
        },
    }
}

pub(crate) fn namespaced_attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    expected_namespace: &[u8],
    expected_local_name: &[u8],
    context: &str,
) -> Result<Option<String>> {
    let mut value = None;
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid {context} attribute: {error}"))
        })?;
        let (namespace, local_name) = reader.resolver().resolve_attribute(attribute.key);
        if is_bound(&namespace, expected_namespace) && local_name.as_ref() == expected_local_name {
            if value.is_some() {
                return Err(Error::InvalidFormat(format!(
                    "duplicate expanded {context} attribute '{}'",
                    String::from_utf8_lossy(expected_local_name)
                )));
            }
            let decoded = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid {context} attribute value: {error}"))
                })?;
            value = Some(try_owned_string(
                &decoded,
                "ODT namespaced attribute value",
            )?);
        }
    }
    Ok(value)
}

pub(crate) fn copy_canonical_attributes(
    reader: &NsReader<&[u8]>,
    source: &BytesStart<'_>,
    element: &mut Element,
    context: &str,
) -> Result<()> {
    for attribute in source.attributes() {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid {context} attribute: {error}"))
        })?;
        if attribute.key.as_ref() == b"xmlns" || attribute.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local_name) = reader.resolver().resolve_attribute(attribute.key);
        let local_name = std::str::from_utf8(local_name.as_ref()).map_err(|_error| {
            Error::InvalidFormat(format!("non-UTF-8 {context} attribute name"))
        })?;
        let name = match namespace {
            ResolveResult::Bound(Namespace(uri)) if uri == OFFICE_NAMESPACE => {
                try_prefixed_name("office", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == TEXT_NAMESPACE => {
                try_prefixed_name("text", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == DRAW_NAMESPACE => {
                try_prefixed_name("draw", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == STYLE_NAMESPACE => {
                try_prefixed_name("style", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == NUMBER_NAMESPACE => {
                try_prefixed_name("number", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == SCRIPT_NAMESPACE => {
                try_prefixed_name("script", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == XLINK_NAMESPACE => {
                try_prefixed_name("xlink", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == XML_NAMESPACE => {
                try_prefixed_name("xml", local_name, "ODT inline attribute name")?
            },
            ResolveResult::Bound(_) | ResolveResult::Unbound => {
                std::str::from_utf8(attribute.key.as_ref())
                    .map_err(|_error| {
                        Error::InvalidFormat(format!("non-UTF-8 {context} attribute name"))
                    })
                    .and_then(|name| try_owned_string(name, "ODT inline attribute name"))?
            },
            ResolveResult::Unknown(prefix) => {
                return Err(Error::InvalidFormat(format!(
                    "unknown {context} attribute namespace prefix '{}'",
                    String::from_utf8_lossy(&prefix)
                )));
            },
        };
        if element.has_attribute(&name) {
            return Err(Error::InvalidFormat(format!(
                "duplicate expanded {context} attribute '{name}'"
            )));
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid {context} attribute value: {error}"))
            })?;
        element.try_set_attribute(&name, &value, "ODT inline element attribute")?;
    }
    Ok(())
}

pub(crate) fn append_text_control(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    output: &mut String,
) -> Result<()> {
    match element.local_name().as_ref() {
        b"s" => {
            let count = namespaced_attribute(reader, element, TEXT_NAMESPACE, b"c", "text:s")?
                .map(|value| {
                    value.parse::<usize>().map_err(|_error| {
                        Error::InvalidFormat("text:c must be a non-negative integer".to_string())
                    })
                })
                .transpose()?
                .unwrap_or(1);
            if count > MAX_SPACE_COUNT {
                return Err(Error::InvalidFormat(format!(
                    "text:s count exceeds {MAX_SPACE_COUNT}"
                )));
            }
            ensure_text_capacity(output, count)?;
            output.extend(std::iter::repeat_n(' ', count));
        },
        b"tab" => append_checked(output, "\t")?,
        b"line-break" => append_checked(output, "\n")?,
        _ => {},
    }
    Ok(())
}

pub(crate) fn append_checked(output: &mut String, value: &str) -> Result<()> {
    ensure_text_capacity(output, value.len())?;
    output.push_str(value);
    Ok(())
}

fn ensure_text_capacity(output: &mut String, additional: usize) -> Result<()> {
    let length = output
        .len()
        .checked_add(additional)
        .ok_or_else(|| Error::InvalidFormat("ODF inline text size overflow".to_string()))?;
    if length > MAX_INLINE_TEXT_BYTES {
        return Err(Error::InvalidFormat(format!(
            "ODF inline text exceeds {MAX_INLINE_TEXT_BYTES} bytes"
        )));
    }
    output
        .try_reserve(additional)
        .map_err(|source| Error::Allocation {
            resource: "ODT inline text projection",
            source,
        })?;
    Ok(())
}

pub(crate) fn decode_reference(reference: &BytesRef<'_>, context: &str) -> Result<String> {
    let character = litchi_odf_common::core::xml::decode_reference(reference)
        .map_err(|error| Error::InvalidFormat(format!("invalid {context} reference: {error}")))?;
    let mut encoded = [0_u8; 4];
    try_owned_string(
        character.encode_utf8(&mut encoded),
        "ODT character reference",
    )
}

// A local name in an XML tag cannot contain character references.
// Use this only to rule out absent tags. Resolve possible matches with
// the namespace-aware reader, including alternate and default prefixes.
pub(crate) fn possible_element(xml: &[u8], names: [&[u8]; 2]) -> bool {
    names.into_iter().any(|needle| {
        memchr::memmem::find_iter(xml, needle).any(|at| {
            xml.get(at + needle.len())
                .is_some_and(|b| b.is_ascii_whitespace() || matches!(b, b'/' | b'>'))
        })
    })
}
