//! Charts written inside their host document instead of a package member.
//!
//! An inline chart has an `office:document` root with a media type. The same
//! chart in a member has an `office:document-content` root.
use crate::{constants::ODF_CHART, namespace::OFFICENS};
use litchi_core::{Error, Result};
use quick_xml::{
    NsReader, XmlVersion,
    events::Event,
    name::{Namespace, ResolveResult},
};

#[cold]
fn invalid(message: &str) -> Error {
    Error::InvalidFormat(message.into())
}

/// The `office:mimetype` of the document root.
///
/// # Errors
/// Returns an error for malformed XML, or for a root that is empty or, if
/// `root` is given, another element than this `office` element.
pub fn mimetype(xml: &str, root: Option<&str>) -> Result<Option<String>> {
    let mut reader = NsReader::from_str(xml);
    loop {
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::InvalidFormat(format!("invalid ODF chart XML: {error}")))?;
        match event {
            Event::Start(element) => {
                if root.is_some_and(|root| {
                    element.local_name().as_ref() != root.as_bytes()
                        || !matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == *OFFICENS.as_bytes())
                }) {
                    return Err(invalid("the inline ODF object has another root"));
                }
                let mut found = None;
                for attribute in element.attributes() {
                    let attribute =
                        attribute.map_err(|_| invalid("invalid ODF chart root attribute"))?;
                    let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                    if local.as_ref() != b"mimetype"
                        || !matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == *OFFICENS.as_bytes())
                    {
                        continue;
                    }
                    let value = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                        .map_err(|_| invalid("invalid office:mimetype of an ODF chart"))?;
                    if found.replace(value.into_owned()).is_some() {
                        return Err(invalid("duplicate office:mimetype of an ODF chart"));
                    }
                }
                return Ok(found);
            },
            Event::Text(value) if value.iter().all(u8::is_ascii_whitespace) => {},
            Event::Decl(_) | Event::Comment(_) | Event::PI(_) => {},
            _ => return Err(invalid("the ODF chart XML has no document root")),
        }
    }
}

/// Give an inline chart the root of a chart member.
///
/// # Errors
/// Returns an error if the root is not a prefixed `office:document`.
pub fn to_content(xml: &str) -> Result<String> {
    rename_root(xml, "document", "document-content", "")
}

/// Give the content of a chart member the root of an inline chart.
///
/// # Errors
/// Returns an error if the root is not a prefixed `office:document-content`.
pub fn from_content(xml: &str) -> Result<String> {
    let added = if mimetype(xml, None)?.is_none() {
        format!(r#" office:mimetype="{ODF_CHART}""#)
    } else {
        String::new()
    };
    rename_root(xml, "document-content", "document", &added)
}

fn rename_root(xml: &str, from: &str, to: &str, added: &str) -> Result<String> {
    let start = if xml.trim_start().starts_with("<?xml") {
        xml.find("?>").map(|end| end + 2)
    } else {
        Some(0)
    };
    // The opening name, up to the first character behind it.
    let open = start.and_then(|start| {
        let start = start + xml[start..].find('<')? + 1;
        let end = xml[start..].find(|c: char| c.is_whitespace() || c == '>' || c == '/')?;
        Some(start..start + end)
    });
    let close = xml.rfind("</").and_then(|start| {
        let end = xml[start..].find('>')?;
        Some(start + 2..start + end)
    });
    let (Some(open), Some(close)) = (open, close) else {
        return Err(invalid("the ODF chart XML has no document root"));
    };
    let name = &xml[open.clone()];
    let prefix = name
        .strip_suffix(from)
        .filter(|prefix| prefix.len() > 1 && prefix.ends_with(':'))
        .ok_or_else(|| invalid("unexpected root of an ODF chart document"))?;
    if open.end > close.start || xml[close.clone()].trim() != name {
        return Err(invalid("the ODF chart root is not closed"));
    }
    Ok([
        &xml[..open.start],
        prefix,
        to,
        added,
        &xml[open.end..close.start],
        prefix,
        to,
        &xml[close.end..],
    ]
    .concat())
}
