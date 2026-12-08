//! Inline semantics the word-processing formats share in Markdown: embedded
//! images, note references and note definitions.
//!
//! An image is written `![alt](<data URI> "title")` with its bytes as a
//! base64 `data:` URI. An image whose bytes cannot be read or have no
//! portable MIME type is written as its alternative-text placeholder
//! `![alt]`. A note reference is written `[^label]` where it stands, and its
//! definition `[^label]: text` after the document body, as `CommonMark`
//! extensions with footnotes (GitHub Flavored Markdown, Pandoc) read them.

#[cfg(any(feature = "doc", feature = "docx"))]
use base64::{Engine as _, engine::general_purpose::STANDARD as BASE64};
#[cfg(any(feature = "doc", feature = "docx"))]
use litchi_markdown::escape;

/// An image of a paragraph or table cell.
#[cfg(any(feature = "doc", feature = "docx"))]
#[derive(Clone, Debug)]
pub(super) struct EmbeddedImage {
    /// The alternative text.
    pub(super) alt: String,
    /// The title, when the source names the image.
    pub(super) title: Option<String>,
    /// The `data:` URI, or empty for the alternative-text placeholder.
    pub(super) data_uri: String,
}

#[cfg(any(feature = "doc", feature = "docx"))]
impl EmbeddedImage {
    /// An image whose bytes are `bytes`, of MIME type `mime`.
    pub(super) fn new(alt: String, title: Option<String>, mime: &str, bytes: &[u8]) -> Self {
        Self {
            alt,
            title,
            data_uri: data_uri(mime, bytes),
        }
    }

    /// The alternative-text placeholder of an image whose bytes are not
    /// available.
    pub(super) fn placeholder(alt: String) -> Self {
        Self {
            alt,
            title: None,
            data_uri: String::new(),
        }
    }

    /// Append the image's Markdown to `output`.
    pub(super) fn write(&self, output: &mut String) {
        output.push_str("![");
        output.push_str(&escape::text(&self.alt));
        output.push(']');
        if self.data_uri.is_empty() {
            return;
        }
        output.push_str("(<");
        output.push_str(&self.data_uri);
        output.push('>');
        if let Some(title) = &self.title {
            output.push_str(" \"");
            output.push_str(&escape::link_title(title));
            output.push('"');
        }
        output.push(')');
    }

    /// Append the image as an HTML `img` element to `output`, for table
    /// cells written as HTML.
    #[cfg(feature = "doc")]
    pub(super) fn write_html(&self, output: &mut String) {
        if self.data_uri.is_empty() {
            output.push_str("![");
            escape_html_attribute(output, &self.alt);
            output.push(']');
            return;
        }
        output.push_str("<img src=\"");
        output.push_str(&self.data_uri);
        output.push_str("\" alt=\"");
        escape_html_attribute(output, &self.alt);
        output.push('"');
        if let Some(title) = &self.title {
            output.push_str(" title=\"");
            escape_html_attribute(output, title);
            output.push('"');
        }
        output.push('>');
    }
}

/// A base64 `data:` URI of `bytes`, of MIME type `mime`.
#[cfg(any(feature = "doc", feature = "docx"))]
pub(super) fn data_uri(mime: &str, bytes: &[u8]) -> String {
    let mut uri = String::with_capacity(
        mime.len()
            .saturating_add(13)
            .saturating_add(bytes.len().div_ceil(3).saturating_mul(4)),
    );
    uri.push_str("data:");
    uri.push_str(mime);
    uri.push_str(";base64,");
    BASE64.encode_string(bytes, &mut uri);
    uri
}

/// Escape `text` for a double-quoted HTML attribute value.
#[cfg(feature = "doc")]
pub(super) fn escape_html_attribute(output: &mut String, text: &str) {
    for character in text.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '"' => output.push_str("&quot;"),
            other => output.push(other),
        }
    }
}

/// A footnote or endnote a paragraph refers to.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub(super) enum NoteKey {
    /// A footnote, by the number the format identifies it with.
    Footnote(u32),
    /// An endnote, by the number the format identifies it with.
    Endnote(u32),
}

impl NoteKey {
    /// The Markdown footnote label: `fn-N` or `en-N`.
    pub(super) fn label(self) -> String {
        match self {
            Self::Footnote(id) => format!("fn-{id}"),
            Self::Endnote(id) => format!("en-{id}"),
        }
    }

    /// Append the note reference `[^label]` to `output`.
    pub(super) fn write_reference(self, output: &mut String) {
        output.push_str("[^");
        output.push_str(&self.label());
        output.push(']');
    }
}

/// Append the note definition `[^label]: body` to `output`, with the body's
/// continuation lines indented by four spaces so that they stay inside it.
pub(super) fn append_note_definition(output: &mut String, key: NoteKey, body: &str) {
    key.write_reference(output);
    output.push_str(": ");
    let mut first = true;
    for line in body.split('\n') {
        if first {
            first = false;
        } else {
            output.push('\n');
            output.push_str("    ");
        }
        output.push_str(line);
    }
    output.push('\n');
}

/// One piece of a projected paragraph, with the index of the run it comes
/// from.
#[cfg(any(feature = "doc", feature = "rtf"))]
#[derive(Debug)]
pub(super) enum Piece {
    /// Shown text of the run, written with the run's formatting.
    Text(String),
    /// Text written without the run's formatting: a field result the
    /// format keeps apart from the runs.
    #[cfg_attr(
        not(feature = "rtf"),
        allow(dead_code, reason = "only the RTF projection writes unformatted text")
    )]
    Plain(String),
    /// The whole run, through the ordinary run writer (an equation).
    #[cfg(feature = "doc")]
    Run,
    /// The start of a link.
    LinkStart,
    /// The end of a link and its destination.
    LinkEnd {
        destination: String,
        title: Option<String>,
    },
    /// A note reference.
    Note(NoteKey),
    /// A picture.
    #[cfg(feature = "doc")]
    Image(EmbeddedImage),
}
