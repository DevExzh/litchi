//! A small, bounded element tree over a WordprocessingML part.

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use std::borrow::Cow;

/// The deepest element nesting accepted.
const MAX_DEPTH: usize = 256;
/// The most elements one part may hold.
const MAX_NODES: usize = 4_000_000;

/// One element. Names and attribute keys drop their prefix, except
/// relationship attributes, which keep `r:`.
#[derive(Debug, Clone, Default)]
pub(super) struct Node {
    pub(super) name: Cow<'static, str>,
    attributes: Vec<(Cow<'static, str>, String)>,
    pub(super) children: Vec<Child>,
}

/// An element's child.
#[derive(Debug, Clone)]
pub(super) enum Child {
    Element(Node),
    Text(String),
}

impl Node {
    fn push_child(&mut self, child: Child) {
        if self.children.is_empty() {
            // Each slot can hold a full Node. Typical text elements have
            // one text child and runs have properties followed by text.
            self.children.reserve_exact(match child {
                Child::Text(_) => 1,
                Child::Element(_) => 2,
            });
        }
        self.children.push(child);
    }

    /// The value of attribute `key` (a local name, or `r:id` style).
    pub(super) fn attr(&self, key: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(name, _)| name == key)
            .map(|(_, value)| value.as_str())
    }

    /// Every child element.
    pub(super) fn elements(&self) -> impl Iterator<Item = &Node> {
        self.children.iter().filter_map(|child| match child {
            Child::Element(node) => Some(node),
            Child::Text(_) => None,
        })
    }

    /// The first child element named `name`.
    pub(super) fn child(&self, name: &str) -> Option<&Node> {
        self.elements().find(|node| node.name == name)
    }

    /// Every child element named `name`.
    pub(super) fn children_named<'a>(&'a self, name: &'a str) -> impl Iterator<Item = &'a Node> {
        self.elements().filter(move |node| node.name == name)
    }

    /// The `w:val` of child `name`.
    pub(super) fn child_val(&self, name: &str) -> Option<&str> {
        self.child(name).and_then(|node| node.attr("val"))
    }

    /// The concatenated character data of this element and its descendants.
    pub(super) fn text(&self) -> String {
        let mut out = String::new();
        self.collect_text(&mut out);
        out
    }

    fn collect_text(&self, out: &mut String) {
        for child in &self.children {
            match child {
                Child::Text(text) => out.push_str(text),
                Child::Element(node) => node.collect_text(out),
            }
        }
    }

    /// The first descendant (depth first) named `name`.
    pub(super) fn find(&self, name: &str) -> Option<&Node> {
        for node in self.elements() {
            if node.name == name {
                return Some(node);
            }
            if let Some(found) = node.find(name) {
                return Some(found);
            }
        }
        None
    }

    /// Serialize this bounded subtree as an OMML fragment.
    ///
    /// The document walker intentionally keeps only local names. Math
    /// elements are therefore given the canonical `m:` prefix when this
    /// method is used to hand a subtree to the equation codec.
    #[cfg(feature = "equation")]
    pub(super) fn xml_fragment(&self) -> String {
        let mut output = String::new();
        write_xml(self, &mut output, true);
        output
    }
}

#[cfg(feature = "equation")]
fn write_xml(node: &Node, output: &mut String, root: bool) {
    let name = if node.name.contains(':') {
        node.name.to_string()
    } else if matches!(
        node.name.as_ref(),
        "rPr" | "rFonts" | "color" | "sz" | "vertAlign"
    ) {
        format!("w:{}", node.name)
    } else {
        format!("m:{}", node.name)
    };
    output.push('<');
    output.push_str(&name);
    if root {
        output.push_str(" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"");
    }
    for (key, value) in &node.attributes {
        output.push(' ');
        output.push_str(
            if key.contains(':') {
                key.to_string()
            } else if node.name == "rFonts" {
                format!("w:{key}")
            } else {
                format!("m:{key}")
            }
            .as_str(),
        );
        output.push_str("=\"");
        escape_xml(output, value, true);
        output.push('"');
    }
    if node.children.is_empty() {
        output.push_str("/>");
        return;
    }
    output.push('>');
    for child in &node.children {
        match child {
            Child::Element(child) => write_xml(child, output, false),
            Child::Text(text) => escape_xml(output, text, false),
        }
    }
    output.push_str("</");
    output.push_str(&name);
    output.push('>');
}

#[cfg(feature = "equation")]
fn escape_xml(output: &mut String, value: &str, attribute: bool) {
    for character in value.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '"' if attribute => output.push_str("&quot;"),
            '\'' if attribute => output.push_str("&apos;"),
            character => output.push(character),
        }
    }
}

// Conversion readback encounters the same short names in almost every
// paragraph and run. Share these literals without interning input strings.
fn local(name: &[u8]) -> Cow<'static, str> {
    let local = quick_xml::name::QName(name).local_name();
    Cow::Borrowed(match local.as_ref() {
        b"r" => "r",
        b"p" => "p",
        b"t" => "t",
        b"rPr" => "rPr",
        b"pPr" => "pPr",
        b"b" => "b",
        b"i" => "i",
        b"u" => "u",
        b"sz" => "sz",
        b"szCs" => "szCs",
        b"color" => "color",
        b"lang" => "lang",
        b"rFonts" => "rFonts",
        b"ascii" => "ascii",
        b"hAnsi" => "hAnsi",
        b"val" => "val",
        b"space" => "space",
        b"style" => "style",
        b"rStyle" => "rStyle",
        b"pStyle" => "pStyle",
        b"spacing" => "spacing",
        b"ind" => "ind",
        b"tbl" => "tbl",
        b"tr" => "tr",
        b"tc" => "tc",
        b"tcPr" => "tcPr",
        other => return Cow::Owned(String::from_utf8_lossy(other).into_owned()),
    })
}

fn start(element: &BytesStart<'_>) -> Node {
    let mut node = Node {
        name: local(element.name().as_ref()),
        ..Node::default()
    };
    // Size common multi-attribute elements such as rFonts in one allocation.
    // Probe at most eight names since malformed or duplicate attributes
    // can be skipped by the first-wins iterator.
    let initial = litchi_ooxml_common::xml::attributes::count_up_to(element, 7);
    node.attributes.reserve_exact(initial);
    for attribute in litchi_ooxml_common::xml::attributes::first_wins(element).flatten() {
        let key = if attribute.key.as_ref().starts_with(b"r:") {
            Cow::Owned(String::from_utf8_lossy(attribute.key.as_ref()).into_owned())
        } else {
            local(attribute.key.as_ref())
        };
        let value = attribute
            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
            .map(|value| value.into_owned())
            .unwrap_or_default();
        node.attributes.push((key, value));
    }
    node
}

/// Parses `bytes` into its root element, or `None` when it is not
/// well-formed or exceeds the bounds.
pub(super) fn parse(bytes: &[u8]) -> Option<Node> {
    let mut reader = Reader::from_reader(bytes);
    let mut stack: Vec<Node> = vec![Node::default()];
    let mut nodes = 0usize;
    loop {
        match reader.read_event().ok()? {
            Event::Start(element) => {
                nodes += 1;
                if stack.len() > MAX_DEPTH || nodes > MAX_NODES {
                    return None;
                }
                stack.push(start(&element));
            },
            Event::Empty(element) => {
                nodes += 1;
                if nodes > MAX_NODES {
                    return None;
                }
                let node = start(&element);
                stack.last_mut()?.push_child(Child::Element(node));
            },
            Event::End(_) => {
                let node = stack.pop()?;
                stack.last_mut()?.push_child(Child::Element(node));
            },
            Event::Text(text) => {
                let text = text.decode().ok()?.into_owned();
                stack.last_mut()?.push_child(Child::Text(text));
            },
            Event::CData(data) => {
                let text = String::from_utf8_lossy(&data).into_owned();
                stack.last_mut()?.push_child(Child::Text(text));
            },
            Event::GeneralRef(reference) => {
                let name = String::from_utf8_lossy(&reference).into_owned();
                let text = match name.as_str() {
                    "amp" => "&".to_owned(),
                    "lt" => "<".to_owned(),
                    "gt" => ">".to_owned(),
                    "quot" => "\"".to_owned(),
                    "apos" => "'".to_owned(),
                    other => other
                        .strip_prefix("#x")
                        .and_then(|hex| u32::from_str_radix(hex, 16).ok())
                        .or_else(|| other.strip_prefix('#').and_then(|dec| dec.parse().ok()))
                        .and_then(char::from_u32)
                        .map(String::from)
                        .unwrap_or_default(),
                };
                stack.last_mut()?.push_child(Child::Text(text));
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let root = stack.pop()?;
    if !stack.is_empty() {
        return None;
    }
    root.children.into_iter().find_map(|child| match child {
        Child::Element(node) => Some(node),
        Child::Text(_) => None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn attribute_storage_fits_common_tags_and_bounds_duplicate_estimates() {
        let fonts = parse(br#"<w:rFonts w:ascii="A=B" w:hAnsi="C"/>"#).unwrap();
        assert_eq!(fonts.attributes.capacity(), 2);
        assert_eq!(fonts.attr("ascii"), Some("A=B"));
        assert_eq!(fonts.attr("hAnsi"), Some("C"));

        let repeated = format!(
            r#"<r val="first"{} r:id="x"/>"#,
            r#" val="other""#.repeat(512)
        );
        let run = parse(repeated.as_bytes()).unwrap();
        assert_eq!(run.attributes.len(), 2);
        assert!(run.attributes.capacity() <= 8);
        assert_eq!(run.attr("val"), Some("first"));
        assert_eq!(run.attr("r:id"), Some("x"));
    }

    #[test]
    fn common_runs_keep_two_child_slots_and_longer_runs_grow_in_order() {
        let node =
            parse(b"<p><r><rPr/><t>One</t></r><r><t>Two</t><br/><t>Three</t></r></p>").unwrap();
        let mut runs = node.elements();
        let first = runs.next().unwrap();
        assert_eq!(first.children.capacity(), 2);
        assert_eq!(first.child("t").unwrap().children.capacity(), 1);
        let second = runs.next().unwrap();
        assert_eq!(second.children.len(), 3);
        assert_eq!(node.text(), "OneTwoThree");
    }
}
