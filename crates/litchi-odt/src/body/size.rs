//! How much audited XML an appended node or formatting change authors.

use super::xml::{Ns, Prefixes};
use super::{Body, NewNode, ParagraphPropertyUpdate, TextPropertyUpdate};

/// The charge for one element or attribute besides its value, with prefixes
/// of ordinary length. No generated name is longer. The charge exceeds the
/// written bytes so that a byte bound also bounds elements, attributes and events.
const ITEM: usize = 64;

/// The charge for one escaped character. The XML reader reports the reference
/// and the text after it as separate events, which the audit also limits.
const REFERENCE: usize = 24;

/// The items around derived properties: the style element with its name and
/// family, the properties elements and the reference to the style.
const STYLE_ITEMS: usize = 6;

/// An upper bound for the markup that `text` in a new element and a new
/// automatic style with `character` and `paragraph` properties add to the
/// content part. Callers sharing one publication between several appends
/// use it to stay below the audit limits of authored XML.
#[doc(hidden)]
#[must_use]
pub fn authored_size(
    body: Body<'_>,
    text: &str,
    character: &TextPropertyUpdate,
    paragraph: &ParagraphPropertyUpdate,
) -> usize {
    size(body.prefixes(), text, character, paragraph)
}

impl NewNode {
    /// Audited markup for a paragraph or run that can share an append transaction.
    #[doc(hidden)]
    #[must_use]
    pub fn append_size(&self, body: Body<'_>) -> Option<usize> {
        let p = body.prefixes();
        let (text, style, properties) = match self {
            Self::Span { text, properties } => {
                return Some(size(p, text, properties, &Default::default()));
            },
            Self::Link(link) => {
                let none = Default::default();
                let attributes = [Some(&link.href), link.title.as_ref()]
                    .into_iter()
                    .chain([link.target_frame.as_ref(), link.style.as_ref()])
                    .flatten()
                    .map(|value| size(p, value, &Default::default(), &none))
                    .fold(0, usize::saturating_add);
                return Some(
                    size(p, &link.text, &link.properties, &none)
                        .saturating_add(attributes)
                        .saturating_add(2 * (ITEM + p.prefix(Ns::Text).len())),
                );
            },
            Self::Comment(comment) => {
                let none = Default::default();
                let fields = &comment.fields;
                let strings = [&fields.author, &fields.date, &fields.initials];
                // The element with its attributes and the end of its range.
                let mut bytes = size(p, &comment.text, &Default::default(), &none)
                    .saturating_add(8 * (ITEM + 2 * p.prefix(Ns::Office).len()));
                for value in strings.into_iter().flatten() {
                    bytes = bytes.saturating_add(size(p, value, &Default::default(), &none));
                }
                return Some(bytes);
            },
            Self::Bookmark { name } => {
                return Some(size(p, name, &Default::default(), &Default::default()));
            },
            Self::Footnote { text } | Self::Endnote { text } => {
                return Some(note(p, text, &Default::default(), &Default::default()));
            },
            Self::FormattedNote {
                text, properties, ..
            } => return Some(note(p, text, &properties.0, &properties.1)),
            Self::Paragraph { text, style } => (text, style, None),
            Self::FormattedParagraph {
                text,
                style,
                properties,
            } => (text, style, Some(properties)),
            _ => return None,
        };
        let mut bytes = match properties {
            Some(pair) => size(p, text, &pair.0, &pair.1),
            None => size(p, text, &Default::default(), &Default::default()),
        };
        if let Some(super::Numbering::Bullet(level) | super::Numbering::Ordered(level, _)) =
            properties.and_then(|pair| pair.1.numbering)
        {
            let items = 8 + 4 * usize::from(level);
            bytes = bytes.saturating_add(items * (ITEM + p.prefix(Ns::Text).len()));
        }
        if let Some(name) = style {
            bytes = bytes.saturating_add(size(p, name, &Default::default(), &Default::default()));
            // Deriving from an automatic style also copies its markup.
            if properties.is_some()
                && let Some(base) =
                    body.family_style(&body.tree().automatic_names, name, "paragraph")
            {
                bytes = bytes.saturating_add(base.xml().len());
            }
        }
        Some(bytes)
    }
}

/// A note adds its element with two attributes, the citation and the body.
fn note(
    prefixes: &Prefixes,
    text: &str,
    character: &TextPropertyUpdate,
    paragraph: &ParagraphPropertyUpdate,
) -> usize {
    size(prefixes, text, character, paragraph)
        .saturating_add(5 * (ITEM + 2 * prefixes.prefix(Ns::Text).len()))
}

fn size(
    prefixes: &Prefixes,
    text: &str,
    character: &TextPropertyUpdate,
    paragraph: &ParagraphPropertyUpdate,
) -> usize {
    let prefix = [Ns::Text, Ns::Style, Ns::Fo]
        .into_iter()
        .map(|ns| prefixes.prefix(ns).len())
        .fold(0, usize::max);
    // An element names its prefix in both tags.
    let item = ITEM.saturating_add(prefix.saturating_mul(2));
    let mut total = item.saturating_add(escaped(text, item));
    let attributes = [character.attributes(), paragraph.attributes()];
    let tabs = paragraph.tab_stops_xml(prefixes);
    if attributes.iter().all(Vec::is_empty) && tabs.is_none() {
        return total;
    }
    total = total.saturating_add(item.saturating_mul(STYLE_ITEMS));
    for (_, _, value) in attributes.iter().flatten() {
        total = total
            .saturating_add(item)
            .saturating_add(escaped(value, item));
    }
    if let Some(tabs) = tabs {
        let items = memchr::memchr2_iter(b'<', b'=', tabs.as_bytes()).count();
        total = total
            .saturating_add(tabs.len())
            .saturating_add(item.saturating_mul(items));
    }
    total
}

/// The charge for escaped character data. Tabs, line feeds and spaces that do not
/// follow a character become elements; a run of spaces also carries a count.
fn escaped(text: &str, item: usize) -> usize {
    let mut total = 0usize;
    // A run of spaces keeps at most one literal space, after a character;
    // one element encodes the rest.
    let mut literal = false;
    let mut encoded = false;
    for byte in text.bytes() {
        let charge = match byte {
            b'\t' | b'\n' => item,
            b' ' if literal || encoded => 1,
            b' ' => item.saturating_mul(2),
            b'&' | b'<' | b'>' | b'"' | b'\'' => REFERENCE,
            _ => 1,
        };
        total = total.saturating_add(charge);
        encoded = byte == b' ' && !literal;
        literal = !matches!(byte, b' ' | b'\t' | b'\n' | b'\r');
    }
    // A trailing space is encoded even after a character.
    if text.ends_with(' ') {
        total = total.saturating_add(item);
    }
    total
}

#[cfg(test)]
mod tests {
    use super::super::xml::encode_text;
    use super::*;

    #[test]
    fn the_charge_covers_bytes_elements_and_attributes_of_encoded_text() {
        let prefixes = Prefixes::default();
        let plain = "word ".repeat(400);
        for text in [
            "",
            " ",
            "a",
            "a ",
            "a  b",
            "  a",
            "\t \t  \n",
            " \r \r  ",
            "<&>\"'",
            "漢 😀",
            &plain,
        ] {
            let mut encoded = String::new();
            encode_text(&mut encoded, &prefixes, text);
            let items = encoded.matches(['<', '=']).count();
            let charge = size(
                &prefixes,
                text,
                &TextPropertyUpdate::default(),
                &ParagraphPropertyUpdate::default(),
            );
            assert!(charge >= encoded.len(), "{text:?}");
            assert!(charge >= items * ITEM, "{text:?}");
            let references = encoded.matches('&').count();
            assert!(charge >= references * REFERENCE, "{text:?}");
        }
        // Ordinary prose costs about its own length.
        assert!(escaped(&plain, ITEM) < plain.len() + 2 * ITEM);
    }

    #[test]
    fn paragraph_appends_charge_the_cloned_base_and_direct_formatting() {
        let padding = " ".repeat(2048);
        let content = format!(
            r#"<office:document-content xmlns:office="{}" xmlns:style="{}">
            <office:automatic-styles>
              <style:style style:name="P" style:family="text"/>
              <style:style style:name="P" style:family="paragraph">{padding}</style:style>
            </office:automatic-styles><office:body><office:text/></office:body></office:document-content>"#,
            Ns::Office.uri(),
            Ns::Style.uri(),
        );
        let tree = crate::body::Tree::build(&content, None).unwrap();
        let body = tree.view(&content, None);
        let character = TextPropertyUpdate {
            bold: Some(true),
            ..Default::default()
        };
        let paragraph = ParagraphPropertyUpdate {
            keep_lines: Some(true),
            ..Default::default()
        };
        let direct = authored_size(body, "x", &character, &paragraph);
        let add = NewNode::FormattedParagraph {
            text: "x".into(),
            style: Some("P".into()),
            properties: Box::new((character, paragraph)),
        };
        assert!(add.append_size(body).unwrap() >= direct + padding.len());
    }

    #[test]
    fn long_prefixes_and_derived_styles_raise_the_charge() {
        let bold = TextPropertyUpdate {
            bold: Some(true),
            ..TextPropertyUpdate::default()
        };
        let none = ParagraphPropertyUpdate::default();
        let plain = Prefixes::default();
        let long = Prefixes::of_root(&format!(
            "<a xmlns:{}=\"{}\"/>",
            "p".repeat(500),
            Ns::Text.uri()
        ));
        let base = size(&plain, "x", &TextPropertyUpdate::default(), &none);
        assert!(size(&plain, "x", &bold, &none) > base + 3 * ITEM);
        assert!(size(&long, "\t", &TextPropertyUpdate::default(), &none) > 2 * 1000);
    }
}
