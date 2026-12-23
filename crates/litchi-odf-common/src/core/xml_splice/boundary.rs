//! A close and open at the same byte offset form a single insertion.
use super::AuthoredXmlFragment;
use litchi_core::Result;

impl AuthoredXmlFragment {
    /// Audit an end tag followed by the next sibling's start tag.
    /// The assembled document still undergoes the full well-formedness check.
    ///
    /// # Errors
    ///
    /// Returns an error if either tag fails its compact fragment audit.
    pub fn sibling_boundary(close: &str, open: &str) -> Result<Self> {
        let mut end = Self::end_tag(close)?;
        let start = Self::start_tag(open)?;
        end.bytes.extend(start.bytes);
        Ok(end)
    }
}
