//! Compact list tags around source-owned paragraphs.
use super::AuthoredXmlFragment;
use litchi_core::Result;

impl AuthoredXmlFragment {
    /// Audit the tags at a boundary between linked list items.
    /// The assembled part still undergoes the full well-formedness check.
    ///
    /// # Errors
    ///
    /// Returns an error if a tag fails its compact fragment audit.
    pub fn list_boundary(tags: &str) -> Result<Self> {
        let mut bytes = Vec::with_capacity(tags.len());
        for tag in tags.split_inclusive('>') {
            let part = if tag.starts_with("</") {
                Self::end_tag(tag.as_bytes().to_vec())?
            } else if tag.ends_with("/>") {
                Self::markup(tag.as_bytes().to_vec())?
            } else {
                Self::start_tag(tag.as_bytes().to_vec())?
            };
            bytes.extend(part.bytes);
        }
        Ok(Self { bytes })
    }
}
