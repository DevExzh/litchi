//! A small, bounded element tree over a WordprocessingML part.

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

/// The deepest element nesting accepted.
const MAX_DEPTH: usize = 256;
/// The most elements one part may hold.
const MAX_NODES: usize = 4_000_000;

/// One element. Names and attribute keys drop their prefix, except
/// relationship attributes, which keep `r:`.
#[derive(Debug, Clone, Default)]
pub(super) struct Node {
    pub(super) name: String,
    attributes: Vec<(String, String)>,
    pub(super) children: Vec<Child>,
}

/// An element's child.
#[derive(Debug, Clone)]
pub(super) enum Child {
    Element(Node),
    Text(String),
}

impl Node {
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
        node.name.clone()
    } else if matches!(
        node.name.as_str(),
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
                key.clone()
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

fn local(name: &[u8]) -> String {
    let name = String::from_utf8_lossy(name);
    match name.split_once(':') {
        Some((_, local)) => local.to_owned(),
        None => name.into_owned(),
    }
}

fn start(element: &BytesStart<'_>) -> Node {
    let mut node = Node {
        name: local(element.name().as_ref()),
        ..Node::default()
    };
    for attribute in litchi_ooxml_common::xml::attributes::first_wins(element).flatten() {
        let raw = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
        let key = if raw.starts_with("r:") {
            raw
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
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer).ok()? {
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
                stack.last_mut()?.children.push(Child::Element(node));
            },
            Event::End(_) => {
                let node = stack.pop()?;
                stack.last_mut()?.children.push(Child::Element(node));
            },
            Event::Text(text) => {
                let text = text.decode().ok()?.into_owned();
                stack.last_mut()?.children.push(Child::Text(text));
            },
            Event::CData(data) => {
                let text = String::from_utf8_lossy(&data).into_owned();
                stack.last_mut()?.children.push(Child::Text(text));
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
                stack.last_mut()?.children.push(Child::Text(text));
            },
            Event::Eof => break,
            _ => {},
        }
        buffer.clear();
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
