//! Markup that text and its shared formatting describe completely.
use super::parts::Region;
use super::xml::{self, Ns, Prefixes};
use super::{Node, TextField};

/// Whether `xml` holds only paragraphs, spans, white space and the parts of a
/// note that is numbered automatically.
fn is_plain(prefixes: &Prefixes, xml: &str) -> bool {
    let mut rest = xml;
    while let Some(start) = rest.find('<') {
        rest = &rest[start..];
        let Some(end) = xml::tag_end(rest.as_bytes(), 0) else {
            return false;
        };
        let tag = &rest[..end];
        rest = &rest[end..];
        if tag.starts_with("</") {
            continue;
        }
        let plain = match prefixes.resolve(xml::tag_name(tag).as_bytes()) {
            Some((Ns::Text, b"note-citation")) => {
                xml::attribute(tag, prefixes, Ns::Text, "label").is_none()
            },
            Some((Ns::Text, name)) => matches!(
                name,
                b"p" | b"span" | b"s" | b"tab" | b"line-break" | b"soft-page-break" | b"note-body"
            ),
            _ => false,
        };
        if !plain {
            return false;
        }
    }
    true
}

impl Node<'_> {
    /// Whether the content holds no list, table, field, frame, link, mark or
    /// other element that its text leaves out, nor a note mark of its own.
    #[must_use]
    pub fn has_plain_markup(self) -> bool {
        is_plain(
            self.body().prefixes(),
            &self.body().content()[self.content_range()],
        )
    }
}

impl Region<'_> {
    /// [`Node::has_plain_markup`] of the region, apart from its trailing
    /// `field` when that has the default display.
    #[must_use]
    pub fn has_plain_markup(self, field: Option<&TextField<'_>>) -> bool {
        let (range, xml) = (self.range(), self.xml());
        let prefixes = self.style_prefixes();
        let content = self.content_range();
        let (first, second) = match field {
            Some(field) if field.has_default_display() => {
                let at = field.range();
                (content.start..at.start, at.end..content.end)
            },
            Some(_) => return false,
            None => (content.clone(), content.end..content.end),
        };
        [first, second].into_iter().all(|part| {
            is_plain(
                prefixes,
                &xml[part.start - range.start..part.end - range.start],
            )
        })
    }
}
