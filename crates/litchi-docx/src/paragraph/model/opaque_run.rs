//! Retained run children and their drawing projections.

use super::{Cow, Result, XmlRef};

/// A direct run child whose semantics are not modeled by [`super::RunContent`].
#[derive(Debug, Clone)]
pub struct OpaqueRunContent {
    source: XmlRef,
    word_shape: bool,
}

impl OpaqueRunContent {
    pub(in crate::paragraph) const fn from_xml_ref(source: XmlRef, word_shape: bool) -> Self {
        Self { source, word_shape }
    }

    /// The text of a direct Word shape, empty for a shape without text.
    /// Returns `None` for drawing groups, stories containing more than plain
    /// text, tabs and breaks, and other run children.
    ///
    /// # Errors
    /// Returns an error for malformed drawing markup or an exceeded parser limit.
    pub fn shape_text(&self) -> Result<Option<String>> {
        if !self.word_shape {
            return Ok(None);
        }
        let _admission = self.source.parser_admission()?;
        let objects = crate::drawing::parse(self.xml_bytes())?;
        Ok(objects
            .first()
            .filter(|o| {
                matches!(
                    o.kind(),
                    crate::drawing::Kind::Shape | crate::drawing::Kind::TextBox
                )
            })
            .map(|o| o.text().to_owned()))
    }

    /// Borrow the retained run child exactly as it appeared in source XML.
    ///
    /// The bytes are an XML fragment whose namespace declarations are those in
    /// scope where it appears in the document, which are not repeated on the
    /// fragment's own root element. Use
    /// [`self_contained_xml`](Self::self_contained_xml) to parse it on its own.
    #[must_use]
    pub fn xml_bytes(&self) -> &[u8] {
        self.source.bytes()
    }

    /// The retained run child with every namespace declaration it inherits
    /// re-declared on its own root element, so that it parses standalone.
    ///
    /// # Errors
    ///
    /// Returns an error when the retained range or the document around it
    /// cannot be read, or when a bound on the namespace scan is reached.
    pub fn self_contained_xml(&self) -> Result<Cow<'_, [u8]>> {
        self.source.self_contained_bytes()
    }
    /// The legacy VML picture this child is, when it is a `w:pict`.
    ///
    /// # Errors
    ///
    /// Returns an error when the child's XML is malformed.
    pub fn legacy_picture(&self) -> Result<Option<crate::object::LegacyPicture>> {
        crate::object::parse_legacy_picture(self.xml_bytes())
    }
}
