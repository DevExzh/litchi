//! Charts written inside their host document instead of a package member.
//!
//! An inline chart has an `office:document` root with a media type. The same
//! chart in a member has an `office:document-content` root.
use crate::{
    constants::ODF_CHART,
    namespace::{OFFICENS, namespaced_attribute},
};
use litchi_core::{Error, Result};
use quick_xml::{
    NsReader,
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
                return namespaced_attribute(
                    &reader,
                    &element,
                    OFFICENS.as_bytes(),
                    b"mimetype",
                    "ODF chart root",
                );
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
    prefixed(rename_root(xml, "document", "document-content", None)?)
}

/// Give the content of a chart member the root of an inline chart.
///
/// # Errors
/// Returns an error if the root is not a prefixed `office:document-content`.
pub fn from_content(xml: &str) -> Result<String> {
    let media = mimetype(xml, None)?.is_none().then_some(ODF_CHART);
    prefixed(rename_root(xml, "document-content", "document", media)?)
}

/// Refuse a root in the default namespace, which names no `office` prefix.
fn prefixed(xml: String) -> Result<String> {
    let root = xml
        .rsplit("</")
        .next()
        .and_then(|end| end.split('>').next());
    if root.is_some_and(|name| name.contains(':')) {
        return Ok(xml);
    }
    Err(invalid("the ODF chart root has no namespace prefix"))
}

/// Rename the document root and add an `office:mimetype` if one is given.
///
/// # Errors
/// Returns an error if the root has another local name or is not closed.
pub fn rename_root(xml: &str, from: &str, to: &str, media: Option<&str>) -> Result<String> {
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
        .filter(|prefix| prefix.is_empty() || prefix.ends_with(':'))
        .ok_or_else(|| invalid("unexpected root of an ODF chart document"))?;
    if open.end > close.start || xml[close.clone()].trim() != name {
        return Err(invalid("the ODF chart root is not closed"));
    }
    let added = media.map_or_else(String::new, |media| {
        let prefix = if prefix.is_empty() { "office:" } else { prefix };
        format!(r#" {prefix}mimetype="{media}""#)
    });
    Ok([
        &xml[..open.start],
        prefix,
        to,
        &added,
        &xml[open.end..close.start],
        prefix,
        to,
        &xml[close.end..],
    ]
    .concat())
}

#[cfg(test)]
mod tests {
    use super::*;

    const HEAD: &str = r#"xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#;

    #[test]
    fn the_root_changes_both_ways_and_keeps_the_rest() {
        let content = format!(
            "<?xml version=\"1.0\"?>\n<o:document-content {HEAD}><a/></o:document-content>\n"
        );
        let inline = from_content(&content).unwrap();
        assert_eq!(
            mimetype(&inline, Some("document")).unwrap().as_deref(),
            Some(ODF_CHART)
        );
        assert_eq!(
            to_content(&inline).unwrap(),
            content.replacen(
                "-content",
                &format!(r#"-content o:mimetype="{ODF_CHART}""#),
                1
            )
        );
    }

    #[test]
    fn other_roots_are_refused() {
        for xml in [
            "",
            "<o:document>",
            "<o:document/>",
            "<o:document><a></b>",
            "<o:other></o:other>",
            "<document></document >",
        ] {
            assert!(to_content(xml).is_err(), "{xml}");
        }
        assert!(rename_root("<document></document>", "document", "x", None).is_ok());
        assert!(mimetype("<document/>", None).is_err());
        assert!(mimetype("<document></document>", Some("document")).is_err());
    }
}
