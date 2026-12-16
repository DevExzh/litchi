//! A minimal XML writer for the WordprocessingML parts.

use std::fmt::Write as _;

/// An XML document under construction.
#[derive(Debug, Default)]
pub(super) struct Xml {
    out: String,
}

/// Characters XML 1.0 cannot carry, even escaped.
fn is_xml_char(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{A}' | '\u{D}' | '\u{20}'..='\u{D7FF}' | '\u{E000}'..='\u{FFFD}' | '\u{10000}'..)
}

fn escape_into(out: &mut String, text: &str, attribute: bool) {
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\t' | '\n' | '\r' if attribute => {
                let _ = write!(out, "&#x{:X};", u32::from(character));
            },
            character if is_xml_char(character) => out.push(character),
            _ => {},
        }
    }
}

impl Xml {
    /// A document starting with the XML declaration.
    pub(super) fn document() -> Self {
        Self {
            out: String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"),
        }
    }

    /// A fragment without declaration.
    pub(super) fn fragment() -> Self {
        Self::default()
    }

    fn start(&mut self, name: &str, attributes: &[(&str, &str)]) {
        self.out.push('<');
        self.out.push_str(name);
        for (key, value) in attributes {
            self.out.push(' ');
            self.out.push_str(key);
            self.out.push_str("=\"");
            escape_into(&mut self.out, value, true);
            self.out.push('"');
        }
    }

    /// `<name attributes>`.
    pub(super) fn open(&mut self, name: &str, attributes: &[(&str, &str)]) {
        self.start(name, attributes);
        self.out.push('>');
    }

    /// `<name attributes/>`.
    pub(super) fn empty(&mut self, name: &str, attributes: &[(&str, &str)]) {
        self.start(name, attributes);
        self.out.push_str("/>");
    }

    /// `</name>`.
    pub(super) fn close(&mut self, name: &str) {
        self.out.push_str("</");
        self.out.push_str(name);
        self.out.push('>');
    }

    /// Escaped character data.
    pub(super) fn text(&mut self, text: &str) {
        escape_into(&mut self.out, text, false);
    }

    /// `<name attributes>text</name>`.
    pub(super) fn element(&mut self, name: &str, attributes: &[(&str, &str)], text: &str) {
        self.open(name, attributes);
        self.text(text);
        self.close(name);
    }

    /// `<name w:val="value"/>`.
    pub(super) fn val(&mut self, name: &str, value: &str) {
        self.empty(name, &[("w:val", value)]);
    }

    /// An on/off property: `<name/>` or `<name w:val="0"/>`.
    pub(super) fn toggle(&mut self, name: &str, value: Option<bool>) {
        match value {
            Some(true) => self.empty(name, &[]),
            Some(false) => self.empty(name, &[("w:val", "0")]),
            None => {},
        }
    }

    /// Appends pre-built markup.
    pub(super) fn raw(&mut self, markup: &str) {
        self.out.push_str(markup);
    }

    /// Write a property container directly into the part. An empty
    /// container must disappear even when nested inside another one.
    pub(super) fn optional(
        &mut self,
        name: &str,
        write: impl FnOnce(&mut Self) -> crate::Result<()>,
    ) -> crate::Result<()> {
        let start = self.out.len();
        self.open(name, &[]);
        let content = self.out.len();
        let result = write(self);
        if self.out.len() == content || result.is_err() {
            self.out.truncate(start);
        } else {
            self.close(name);
        }
        result
    }

    pub(super) fn into_string(self) -> String {
        self.out
    }

    pub(super) fn into_bytes(self) -> Vec<u8> {
        self.out.into_bytes()
    }
}

/// The namespace declarations of a WordprocessingML story root.
pub(super) const STORY_NAMESPACES: &[(&str, &str)] = &[
    (
        "xmlns:w",
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    ),
    (
        "xmlns:r",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    ),
    (
        "xmlns:wp",
        "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    ),
    (
        "xmlns:a",
        "http://schemas.openxmlformats.org/drawingml/2006/main",
    ),
    (
        "xmlns:pic",
        "http://schemas.openxmlformats.org/drawingml/2006/picture",
    ),
    (
        "xmlns:m",
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
    ),
];

#[test]
fn empty_nested_properties_leave_no_markup() {
    let mut xml = Xml::fragment();
    xml.raw("before");
    xml.optional("w:pPr", |p| p.optional("w:rPr", |_| Ok(())))
        .unwrap();
    xml.optional("w:pPr", |p| {
        p.optional("w:rPr", |r| {
            r.toggle("w:b", Some(true));
            Ok(())
        })
    })
    .unwrap();
    assert_eq!(
        xml.into_string(),
        "before<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>"
    );
}
