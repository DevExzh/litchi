//! A small, bounded element tree over a WordprocessingML part.

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use std::borrow::Cow;

/// The deepest element nesting accepted.
const MAX_DEPTH: usize = 256;
/// The most elements one part may hold.
const MAX_NODES: usize = 4_000_000;

// Entries are in document order. The end of an element is the index
// immediately after its descendants, so walking siblings skips whole
// subtrees. Attribute ranges are delimited by the next entry's offset.
// Text has no subtree and uses zero as its end.
struct Entry<'a> {
    value: Cow<'a, str>,
    end: usize,
    attributes: usize,
}

type Attribute = (Cow<'static, str>, String);

#[derive(Default)]
pub(super) struct Tree<'a> {
    entries: Vec<Entry<'a>>,
    attributes: Vec<Attribute>,
    root: usize,
}

/// A view of an element and its descendants within a validated part.
#[derive(Clone, Copy)]
pub(super) struct Node<'a> {
    tree: &'a Tree<'a>,
    index: usize,
}

impl Tree<'_> {
    pub(super) fn root(&self) -> Node<'_> {
        Node {
            tree: self,
            index: self.root,
        }
    }
}

impl<'a> Node<'a> {
    pub(super) fn name(self) -> &'a str {
        &self.tree.entries[self.index].value
    }

    fn attributes(self) -> &'a [Attribute] {
        let start = self.tree.entries[self.index].attributes;
        let end = self
            .tree
            .entries
            .get(self.index + 1)
            .map_or(self.tree.attributes.len(), |next| next.attributes);
        &self.tree.attributes[start..end]
    }

    pub(super) fn attr(self, key: &str) -> Option<&'a str> {
        self.attributes()
            .iter()
            .find(|(name, _)| name == key)
            .map(|(_, value)| value.as_str())
    }

    /// Whether the name of some attribute passes `test`.
    pub(super) fn any_attr(self, test: impl Fn(&str) -> bool) -> bool {
        self.attributes().iter().any(|(name, _)| test(name))
    }

    fn descendants(self) -> std::ops::Range<usize> {
        self.index + 1..self.tree.entries[self.index].end
    }

    fn children(self) -> impl Iterator<Item = Self> {
        let mut range = self.descendants();
        std::iter::from_fn(move || {
            let index = range.next()?;
            let end = self.tree.entries[index].end;
            if end != 0 {
                range.start = end;
            }
            Some(Self {
                tree: self.tree,
                index,
            })
        })
    }

    pub(super) fn elements(self) -> impl Iterator<Item = Self> {
        self.children()
            .filter(|child| child.tree.entries[child.index].end != 0)
    }

    pub(super) fn child(self, name: &str) -> Option<Self> {
        self.elements().find(|node| node.name() == name)
    }

    pub(super) fn children_named(self, name: &str) -> impl Iterator<Item = Self> {
        self.elements().filter(move |node| node.name() == name)
    }

    pub(super) fn child_val(self, name: &str) -> Option<&'a str> {
        self.child(name).and_then(|node| node.attr("val"))
    }

    /// The elements, texts and attribute bytes below this element.
    pub(super) fn size(self) -> usize {
        let range = self.descendants();
        let elements = range.len();
        range
            .map(|index| Self { index, ..self })
            .flat_map(Self::attributes)
            .fold(elements, |size, (_, value)| size + value.len())
    }

    pub(super) fn has_text(self) -> bool {
        self.tree.entries[self.descendants()]
            .iter()
            .any(|entry| entry.end == 0 && !entry.value.is_empty())
    }

    /// Concatenate character data without recursing through the tree.
    pub(super) fn text(self) -> String {
        let mut out = String::new();
        for entry in &self.tree.entries[self.descendants()] {
            if entry.end == 0 {
                out.push_str(&entry.value);
            }
        }
        out
    }

    /// Flatten character data while omitting entire removed subtrees.
    pub(super) fn text_except(self, removed: &dyn Fn(Self) -> bool) -> String {
        let mut out = String::new();
        let mut range = self.descendants();
        while let Some(index) = range.next() {
            let entry = &self.tree.entries[index];
            if entry.end == 0 {
                out.push_str(&entry.value);
            } else if removed(Self { index, ..self }) {
                range.start = entry.end;
            }
        }
        out
    }

    pub(super) fn find(self, name: &str) -> Option<Self> {
        self.descendants().find_map(|index| {
            let entry = &self.tree.entries[index];
            (entry.end != 0 && entry.value == name).then_some(Self {
                tree: self.tree,
                index,
            })
        })
    }

    /// Associate the chosen blip with its own fill, even in a group.
    pub(super) fn picture_blip(self) -> Option<(Self, Option<Self>)> {
        let mut fill = None;
        for index in self.descendants() {
            let entry = &self.tree.entries[index];
            if entry.end == 0 {
                continue;
            }
            let node = Self { index, ..self };
            match node.name() {
                "blipFill" => fill = Some(node),
                "blip" => {
                    let rect = fill
                        .filter(|f| f.tree.entries[f.index].end > index)
                        .and_then(|f| f.child("srcRect"));
                    return Some((node, rect));
                },
                _ => {},
            }
        }
        None
    }

    pub(super) fn crop(self) -> Option<[i32; 4]> {
        let edge = |key| litchi_drawingml::lexical::percentage(self.attr(key).unwrap_or("0")).ok();
        Some([edge("l")?, edge("t")?, edge("r")?, edge("b")?])
    }

    /// The crop of a VML `imagedata`: 1/65536 units with the suffix `f`,
    /// percentages or plain fractions.
    pub(super) fn vml_crop(self) -> Option<[i32; 4]> {
        let edge = |key| {
            let value = self.attr(key).unwrap_or("0").trim();
            let (number, unit) = if let Some(n) = value.strip_suffix('f') {
                (n, 100_000. / 65_536.)
            } else if let Some(n) = value.strip_suffix('%') {
                (n, 1_000.)
            } else {
                (value, 100_000.)
            };
            let edge = (number.parse::<f64>().ok()? * unit).round();
            (edge.abs() <= f64::from(i32::MAX)).then_some(edge as i32)
        };
        Some([
            edge("cropleft")?,
            edge("croptop")?,
            edge("cropright")?,
            edge("cropbottom")?,
        ])
    }

    /// Serialize this bounded subtree as an OMML fragment.
    ///
    /// The document walker intentionally keeps only local names. Math
    /// elements are therefore given the canonical `m:` prefix when this
    /// method is used to hand a subtree to the equation codec.
    #[cfg(feature = "equation")]
    pub(super) fn xml_fragment(self) -> String {
        let mut output = String::new();
        write_xml(self, &mut output, true);
        output
    }
}

#[cfg(feature = "equation")]
fn write_xml(node: Node<'_>, output: &mut String, root: bool) {
    let name = if node.name().contains(':') {
        node.name().to_string()
    } else if matches!(node.name(), "rPr" | "rFonts" | "color" | "sz" | "vertAlign") {
        format!("w:{}", node.name())
    } else {
        format!("m:{}", node.name())
    };
    output.push('<');
    output.push_str(&name);
    if root {
        output.push_str(" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"");
    }
    for (key, value) in node.attributes() {
        output.push(' ');
        output.push_str(
            if key.contains(':') {
                key.to_string()
            } else if node.name() == "rFonts" {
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
    if node.descendants().is_empty() {
        output.push_str("/>");
        return;
    }
    output.push('>');
    for child in node.children() {
        let entry = &child.tree.entries[child.index];
        if entry.end == 0 {
            escape_xml(output, &entry.value, false);
        } else {
            write_xml(child, output, false);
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

impl<'a> Tree<'a> {
    fn push(&mut self, value: Cow<'a, str>, end: usize) {
        self.entries.push(Entry {
            value,
            end,
            attributes: self.attributes.len(),
        });
    }

    fn start(&mut self, element: &BytesStart<'_>) {
        let index = self.entries.len();
        self.push(local(element.name().as_ref()), index + 1);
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
            self.attributes.push((key, value));
        }
    }
}

/// Validate the complete part before projecting any content. Keep the
/// first root even when the reader accepts additional top-level elements.
pub(super) fn parse(bytes: &[u8]) -> Option<Tree<'_>> {
    let mut reader = Reader::from_reader(bytes);
    let mut tree = Tree::default();
    let mut stack = Vec::new();
    let mut nodes = 0usize;
    loop {
        let event = reader.read_event().ok()?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                if nodes == 0 {
                    tree.root = tree.entries.len();
                }
                nodes += 1;
                if nodes > MAX_NODES {
                    return None;
                }
                if matches!(event, Event::Start(_)) {
                    if stack.len() >= MAX_DEPTH {
                        return None;
                    }
                    stack.push(tree.entries.len());
                }
                tree.start(element);
            },
            Event::End(_) => {
                let index = stack.pop()?;
                tree.entries[index].end = tree.entries.len();
            },
            Event::Text(text) => tree.push(text.decode().ok()?, 0),
            Event::CData(data) => {
                tree.push(Cow::Owned(String::from_utf8_lossy(&data).into_owned()), 0)
            },
            Event::GeneralRef(reference) => {
                let name = String::from_utf8_lossy(&reference);
                let text = match name.as_ref() {
                    "amp" => Cow::Borrowed("&"),
                    "lt" => Cow::Borrowed("<"),
                    "gt" => Cow::Borrowed(">"),
                    "quot" => Cow::Borrowed("\""),
                    "apos" => Cow::Borrowed("'"),
                    other => Cow::Owned(
                        other
                            .strip_prefix("#x")
                            .and_then(|hex| u32::from_str_radix(hex, 16).ok())
                            .or_else(|| other.strip_prefix('#').and_then(|dec| dec.parse().ok()))
                            .and_then(char::from_u32)
                            .map(String::from)
                            .unwrap_or_default(),
                    ),
                };
                tree.push(text, 0);
            },
            Event::Eof => break,
            _ => {},
        }
    }
    (stack.is_empty() && nodes != 0).then_some(tree)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn attributes_are_contiguous_and_keep_first_values() {
        let fonts =
            parse(br#"<w:rFonts w:ascii="A=B" w:hAnsi="C"><empty/><other val="1"/></w:rFonts>"#)
                .unwrap();
        assert_eq!(fonts.attributes.len(), 3);
        assert_eq!(fonts.root().attr("ascii"), Some("A=B"));
        assert_eq!(fonts.root().attr("hAnsi"), Some("C"));
        assert_eq!(fonts.root().child("empty").unwrap().attr("val"), None);
        assert_eq!(fonts.root().child("other").unwrap().attr("val"), Some("1"));

        let repeated = format!(
            r#"<r val="first"{} r:id="x"/>"#,
            r#" val="other""#.repeat(512)
        );
        let run = parse(repeated.as_bytes()).unwrap();
        assert_eq!(run.attributes.len(), 2);
        assert!(run.attributes.capacity() <= 8);
        assert_eq!(run.root().attr("val"), Some("first"));
        assert_eq!(run.root().attr("r:id"), Some("x"));
    }

    #[test]
    fn sibling_walk_skips_descendants_and_text_stays_in_order() {
        let tree =
            parse(b" <p><r><rPr/><t>One</t></r><r><t>Two</t><br/><t>Three</t></r></p><p>extra</p>")
                .unwrap();
        let node = tree.root();
        let mut runs = node.elements();
        let first = runs.next().unwrap();
        assert_eq!(first.elements().count(), 2);
        assert_eq!(first.child("t").unwrap().text(), "One");
        let second = runs.next().unwrap();
        assert_eq!(second.elements().count(), 3);
        assert_eq!(node.text(), "OneTwoThree");
        assert_eq!(node.find("t").unwrap().text(), "One");
        assert!(runs.next().is_none());
    }

    #[test]
    fn malformed_tails_and_depth_limits_apply_to_the_whole_part() {
        assert!(parse(b"<doc><body><p/></body></doc><tail>").is_none());
        assert!(parse(b"<doc><body><p/></body></doc><tail></bad>").is_none());
        let nested = |n| format!("{}<empty/>{}", "<a>".repeat(n), "</a>".repeat(n));
        assert!(parse(nested(MAX_DEPTH).as_bytes()).is_some());
        assert!(parse(nested(MAX_DEPTH + 1).as_bytes()).is_none());
        let tree = parse(b"<t>one&amp;<![CDATA[two]]>&#x20;&#51;&missing;</t>").unwrap();
        assert_eq!(tree.root().text(), "one&two 3");
    }
}
