//! A bounded element tree over PresentationML parts, and an escaping writer.
//!
//! The PPTX reader walks slides, layouts, masters and themes through this
//! tree. Markup compatibility is resolved while the tree is built: of an
//! `mc:AlternateContent` block the `mc:Fallback` branch is kept when present
//! (it only uses the base vocabulary), otherwise the first `mc:Choice`.

use std::fmt::Write as _;

use crate::hyperlinks::link;
use crate::namespace::NsReader;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

/// Nesting depth beyond which a part is refused.
const MAX_DEPTH: usize = 256;
/// Elements beyond which a part is refused.
const MAX_ELEMENTS: usize = 4_000_000;

/// One element: its prefix and local name, attributes and children.
#[derive(Debug, Clone, Default)]
pub(crate) struct Element {
    /// The namespace prefix as written, empty for none.
    pub(crate) prefix: String,
    /// The local name.
    pub(crate) name: String,
    /// Attributes as `(qualified name, value)`.
    pub(crate) attributes: Vec<(String, String)>,
    /// Child elements in document order.
    pub(crate) children: Vec<Element>,
    /// The concatenated character data directly inside this element.
    pub(crate) text: String,
}

/// Why a part could not be read as a tree.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct TreeError;

impl Element {
    /// Parses `bytes` into the tree of its root element.
    pub(crate) fn parse(bytes: &[u8]) -> Result<Self, TreeError> {
        // Most parts never resolve an action. In particular, parsing the
        // attributes of every freeform vertex twice is expensive.
        let mut plain = Reader::from_reader(bytes);
        let mut scoped = needs_relationships(bytes).then(|| NsReader::strict(bytes));
        let mut fixed = None;
        let mut stack: Vec<Element> = Vec::new();
        // Depth inside a discarded markup-compatibility branch.
        let mut skipping: usize = 0;
        // For each open `mc:AlternateContent`, whether a branch was taken.
        let mut alternates: Vec<(usize, bool, bool)> = Vec::new();
        let mut elements = 0usize;
        let mut root = None;
        loop {
            let event = match &mut scoped {
                Some(reader) => reader.read_event(),
                None => plain.read_event(),
            }
            .map_err(|_| TreeError)?;
            match event {
                Event::Start(_) if skipping > 0 => skipping += 1,
                Event::Empty(_) if skipping > 0 => {},
                Event::Start(start) => {
                    elements += 1;
                    if elements > MAX_ELEMENTS || stack.len() >= MAX_DEPTH {
                        return Err(TreeError);
                    }
                    // Most slides declare every prefix on the root. Keep those
                    // bindings but stop tracking scope on each vertex and run.
                    if elements == 1
                        && let Some(reader) = scoped.as_ref()
                        && memchr::memmem::find(
                            &bytes[reader.buffer_position() as usize..],
                            b"xmlns",
                        )
                        .is_none()
                    {
                        plain = (**reader).clone();
                        fixed = scoped.take();
                    }
                    let element = open(&start, scoped.as_ref().or(fixed.as_ref()))?;
                    if element.prefix == "mc" && element.name == "AlternateContent" {
                        let has_fallback = has_fallback(
                            bytes,
                            scoped
                                .as_ref()
                                .map_or_else(|| plain.buffer_position(), |r| r.buffer_position()),
                        );
                        alternates.push((stack.len(), false, has_fallback));
                        continue;
                    }
                    if element.prefix == "mc"
                        && (element.name == "Choice" || element.name == "Fallback")
                    {
                        if let Some(state) = alternates.last_mut() {
                            let take = if element.name == "Fallback" {
                                !state.1
                            } else {
                                !state.1 && !state.2
                            };
                            if take {
                                state.1 = true;
                                // Transparent: children attach to the parent.
                                alternates.push((usize::MAX, true, true));
                                continue;
                            }
                        }
                        skipping = 1;
                        continue;
                    }
                    stack.push(element);
                },
                Event::Empty(start) => {
                    elements += 1;
                    if elements > MAX_ELEMENTS {
                        return Err(TreeError);
                    }
                    let element = open(&start, scoped.as_ref().or(fixed.as_ref()))?;
                    // A part can bind this prefix to DrawingML for one element.
                    if element.prefix == "mc"
                        && matches!(&*element.name, "AlternateContent" | "Choice" | "Fallback")
                    {
                        continue;
                    }
                    match stack.last_mut() {
                        Some(parent) => parent.children.push(element),
                        None => {
                            root = Some(element);
                            break;
                        },
                    }
                },
                Event::End(_) if skipping > 0 => skipping -= 1,
                Event::End(end) => {
                    let name = end.name();
                    let qualified = name.as_ref();
                    if qualified == b"mc:AlternateContent" {
                        // Pop the transparent marker of a taken branch if any.
                        while alternates.last().is_some_and(|state| state.0 == usize::MAX) {
                            alternates.pop();
                        }
                        alternates.pop();
                        continue;
                    }
                    if qualified == b"mc:Choice" || qualified == b"mc:Fallback" {
                        if alternates.last().is_some_and(|state| state.0 == usize::MAX) {
                            alternates.pop();
                        }
                        continue;
                    }
                    let element = stack.pop().ok_or(TreeError)?;
                    match stack.last_mut() {
                        Some(parent) => parent.children.push(element),
                        None => {
                            root = Some(element);
                            break;
                        },
                    }
                },
                Event::Text(text) if skipping == 0 => {
                    if let Some(current) = stack.last_mut() {
                        let decoded = text.decode().map_err(|_| TreeError)?;
                        current.text.push_str(&decoded);
                    }
                },
                Event::CData(data) if skipping == 0 => {
                    if let Some(current) = stack.last_mut() {
                        let decoded = data.decode().map_err(|_| TreeError)?;
                        current.text.push_str(&decoded);
                    }
                },
                Event::GeneralRef(reference) if skipping == 0 => {
                    if let Some(current) = stack.last_mut() {
                        let name = reference.decode().map_err(|_| TreeError)?;
                        current
                            .text
                            .push(resolve_reference(&name).ok_or(TreeError)?);
                    }
                },
                Event::DocType(_) => return Err(TreeError),
                Event::Eof => break,
                _ => {},
            }
        }
        root.ok_or(TreeError)
    }

    /// Whether this element has local name `name`.
    pub(crate) fn is(&self, name: &str) -> bool {
        self.name == name
    }

    /// The first child with local name `name`.
    pub(crate) fn child(&self, name: &str) -> Option<&Element> {
        self.children.iter().find(|child| child.name == name)
    }

    /// Every child with local name `name`.
    pub(crate) fn children_named<'a>(
        &'a self,
        name: &'a str,
    ) -> impl Iterator<Item = &'a Element> + 'a {
        self.children.iter().filter(move |child| child.name == name)
    }

    /// The element at the end of a path of local names.
    pub(crate) fn path(&self, names: &[&str]) -> Option<&Element> {
        let mut current = self;
        for name in names {
            current = current.child(name)?;
        }
        Some(current)
    }

    /// The first descendant (depth first) with local name `name`.
    pub(crate) fn descendant(&self, name: &str) -> Option<&Element> {
        for child in &self.children {
            if child.name == name {
                return Some(child);
            }
            if let Some(found) = child.descendant(name) {
                return Some(found);
            }
        }
        None
    }

    /// The value of the attribute whose qualified name is `name`, or whose
    /// local name is `name` when `name` has no prefix.
    pub(crate) fn attr(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.as_str())
    }

    /// An attribute parsed as an integer.
    pub(crate) fn attr_i64(&self, name: &str) -> Option<i64> {
        self.attr(name)?.trim().parse().ok()
    }

    /// An attribute parsed as an XML Schema boolean.
    pub(crate) fn attr_bool(&self, name: &str) -> Option<bool> {
        match self.attr(name)?.trim() {
            "1" | "true" | "on" => Some(true),
            "0" | "false" | "off" => Some(false),
            _ => None,
        }
    }
}

/// Whether the `mc:AlternateContent` starting before `offset` holds an
/// `mc:Fallback`, found by scanning to its end.
fn has_fallback(bytes: &[u8], offset: u64) -> bool {
    let start = usize::try_from(offset).unwrap_or(usize::MAX);
    let Some(rest) = bytes.get(start..) else {
        return false;
    };
    let mut depth = 1usize;
    let mut index = 0usize;
    while let Some(next) = memchr::memchr(b'<', &rest[index..]) {
        index += next;
        let tail = &rest[index..];
        if tail.starts_with(b"<mc:AlternateContent") {
            depth += 1;
        } else if tail.starts_with(b"</mc:AlternateContent") {
            depth -= 1;
            if depth == 0 {
                return false;
            }
        } else if depth == 1 && tail.starts_with(b"<mc:Fallback") {
            return true;
        }
        index += 1;
    }
    false
}

/// Color references like `a:hlink` occur throughout themes and master slides.
fn needs_relationships(bytes: &[u8]) -> bool {
    [
        ":embed",
        ":link",
        ":id",
        ":dm",
        "hlinkClick",
        "hlinkHover",
        "hlinkMouseOver",
    ]
    .iter()
    .any(|name| memchr::memmem::find(bytes, name.as_bytes()).is_some())
}

fn open(start: &BytesStart<'_>, reader: Option<&NsReader<&[u8]>>) -> Result<Element, TreeError> {
    let qualified = std::str::from_utf8(start.name().into_inner()).map_err(|_| TreeError)?;
    // Most prefixes are one byte long. A colon is always a UTF-8 boundary.
    let (prefix, name) = match qualified.bytes().position(|byte| byte == b':') {
        Some(at) => (qualified[..at].to_owned(), qualified[at + 1..].to_owned()),
        None => (String::new(), qualified.to_owned()),
    };
    let navigation = reader.is_some()
        && matches!(
            name.as_str(),
            "hlinkClick" | "hlinkMouseOver" | "hlinkHover" | "sldId" | "sld"
        );
    if navigation
        && name.starts_with("hlink")
        && let Some(reader) = reader
        && !litchi_ooxml_common::xml::is_drawingml_name(
            &reader.resolver().resolve_element(start.name()).0,
            start.name(),
            name.as_bytes(),
        )
    {
        return Ok(Element::default());
    }
    let mut attributes = Vec::new();
    for attribute in start.checked_attributes() {
        let attribute = attribute.map_err(|_| TreeError)?;
        let mut key = std::str::from_utf8(attribute.key.as_ref()).map_err(|_| TreeError)?;
        // A declaration such as xmlns:link names a prefix. Only ordinary
        // qualified attributes can reference a relationship.
        if let Some(reader) = reader
            && key.len() >= 4
            && let (local, Some(prefix)) = attribute.key.decompose()
            && !prefix.is_xmlns()
            && let Some(canonical) = match local.as_ref() {
                b"id" => Some("r:id"),
                b"embed" => Some("r:embed"),
                b"link" => Some("r:link"),
                b"dm" => Some("r:dm"),
                _ => None,
            }
        {
            if link::relationship_namespace(&reader.resolver().resolve_attribute(attribute.key).0) {
                key = canonical;
            } else if key == canonical {
                // A foreign binding of r must not shadow a resolved reference.
                continue;
            }
        }
        let value = attribute
            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
            .map_err(|_| TreeError)?
            .into_owned();
        if navigation && key == "r:id" && value.len() > link::MAX_TEXT_BYTES {
            return Err(TreeError);
        }
        attributes.push((key.to_owned(), value));
    }
    Ok(Element {
        prefix,
        name,
        attributes,
        children: Vec::new(),
        text: String::new(),
    })
}

fn resolve_reference(name: &str) -> Option<char> {
    match name {
        "lt" => Some('<'),
        "gt" => Some('>'),
        "amp" => Some('&'),
        "apos" => Some('\''),
        "quot" => Some('"'),
        _ => {
            let number = name.strip_prefix('#')?;
            let code = match number.strip_prefix('x') {
                Some(hex) => u32::from_str_radix(hex, 16).ok()?,
                None => number.parse().ok()?,
            };
            char::from_u32(code)
        },
    }
}

/// Appends `text` escaped for an XML attribute value or character data.
///
/// Characters XML 1.0 cannot hold are dropped.
pub(crate) fn escape_into(out: &mut String, text: &str) {
    for character in text.chars() {
        match character {
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '&' => out.push_str("&amp;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            '\t' | '\n' | '\r' => {
                let _ = write!(out, "&#{};", u32::from(character));
            },
            c if (c as u32) < 0x20 || c == '\u{FFFE}' || c == '\u{FFFF}' => {},
            c => out.push(c),
        }
    }
}

/// `text` escaped for XML.
pub(crate) fn escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    escape_into(&mut out, text);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn skip_namespace_tracking_for_theme_colors() {
        assert!(!needs_relationships(br#"<a:schemeClr val="hlink"/>"#));
        let tree = Element::parse(br#"<p:custShowLst xmlns:p="p" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <p:custShow><p:sldLst><p:sld rel:id="ref"/></p:sldLst></p:custShow>
        </p:custShowLst>"#).unwrap();
        assert_eq!(tree.descendant("sld").unwrap().attr("r:id"), Some("ref"));
    }

    #[test]
    fn declarations_and_foreign_attributes_are_not_relationships() {
        let tree = Element::parse(
            br#"<link:sld xmlns="urn:default" xmlns:link="urn:slides"
            xmlns:embed="urn:drawing" xmlns:id="urn:other" xmlns:dm="urn:diagram"
            xmlns:p="http://purl.oclc.org/ooxml/officeDocument/relationships">
            <link:sldMasterId id="1" p:id="master"/>
            <embed:blip xmlns:r="urn:other" r:embed="wrong" p:link="picture"/>
            <dm:relIds xmlns:r="urn:other" r:dm="wrong" p:dm="data"/>
        </link:sld>"#,
        )
        .unwrap();
        for key in [
            "xmlns",
            "xmlns:link",
            "xmlns:embed",
            "xmlns:id",
            "xmlns:dm",
            "xmlns:p",
        ] {
            assert!(tree.attr(key).is_some(), "{key}");
        }
        for key in ["r:id", "r:embed", "r:link", "r:dm"] {
            assert!(tree.attr(key).is_none(), "{key}");
        }
        assert_eq!(tree.children[0].attr("id"), Some("1"));
        assert_eq!(tree.children[0].attr("r:id"), Some("master"));
        assert_eq!(tree.children[1].attr("r:embed"), None);
        assert_eq!(tree.children[1].attr("r:link"), Some("picture"));
        assert_eq!(tree.children[2].attr("r:dm"), Some("data"));
    }

    #[test]
    fn picture_references_respect_local_bindings_without_clicks() {
        let tree = Element::parse(br#"<root xmlns:r="urn:other" xmlns:rel="http://purl.oclc.org/ooxml/officeDocument/relationships">
          <a:blip r:embed="wrong" rel:link="first"/>
          <a:blip xmlns:img="http://schemas.openxmlformats.org/officeDocument/2006/relationships" img:embed="second"/>
        </root>"#).unwrap();
        assert_eq!(tree.children[0].attr("r:embed"), None);
        assert_eq!(tree.children[0].attr("r:link"), Some("first"));
        assert_eq!(tree.children[1].attr("r:embed"), Some("second"));
    }

    #[test]
    fn root_picture_binding_survives_alternate_content() {
        let tree = Element::parse(br#"<root xmlns:mc="m" xmlns:x="http://purl.oclc.org/ooxml/officeDocument/relationships"><mc:AlternateContent><mc:Choice><a:blip x:embed="skip"/></mc:Choice><mc:Fallback><a:blip x:embed="keep"/></mc:Fallback></mc:AlternateContent></root>"#).unwrap();
        assert_eq!(tree.children[0].attr("r:embed"), Some("keep"));
    }

    #[test]
    fn parses_nested_elements_text_and_references() {
        let tree =
            Element::parse(br#"<?xml version="1.0"?><a:p xmlns:a="x"><a:r><a:t>1 &lt; 2 &#x41;</a:t></a:r><a:br/></a:p>"#)
                .unwrap();
        assert_eq!(tree.name, "p");
        assert_eq!(tree.prefix, "a");
        assert_eq!(tree.path(&["r", "t"]).unwrap().text, "1 < 2 A");
        assert!(tree.child("br").is_some());
    }

    #[test]
    fn keeps_the_fallback_of_alternate_content() {
        let tree = Element::parse(
            br#"<root xmlns:mc="m"><mc:AlternateContent><mc:Choice Requires="p14"><new/></mc:Choice><mc:Fallback><old/></mc:Fallback></mc:AlternateContent><after/></root>"#,
        )
        .unwrap();
        let names: Vec<&str> = tree.children.iter().map(|c| c.name.as_str()).collect();
        assert_eq!(names, ["old", "after"]);
    }

    #[test]
    fn takes_the_choice_without_fallback() {
        let tree = Element::parse(
            br#"<root xmlns:mc="m"><mc:AlternateContent><mc:Choice Requires="p14"><new><x/></new></mc:Choice></mc:AlternateContent></root>"#,
        )
        .unwrap();
        assert_eq!(tree.children[0].name, "new");
        assert_eq!(tree.children[0].children[0].name, "x");
    }

    #[test]
    fn an_empty_element_with_a_rebound_compatibility_prefix_is_kept() {
        let tree = Element::parse(
            br#"<root xmlns:mc="m"><mc:AlternateContent/><mc:hlinkClick xmlns:mc="http://schemas.openxmlformats.org/drawingml/2006/main" tooltip="photo"/><after/></root>"#,
        )
        .unwrap();
        let names: Vec<&str> = tree.children.iter().map(|c| c.name.as_str()).collect();
        assert_eq!(names, ["hlinkClick", "after"]);
    }

    #[test]
    fn refuses_a_doctype_and_garbage() {
        assert!(Element::parse(b"<!DOCTYPE x><x/>").is_err());
        assert!(Element::parse(b"<a><b></a>").is_err());
        assert!(Element::parse(b"").is_err());
    }

    #[test]
    fn escapes_markup() {
        assert_eq!(escape("a<b & \"c\"\u{1}"), "a&lt;b &amp; &quot;c&quot;");
    }
}
