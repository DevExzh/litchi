//! Adjacent list tags around source-owned paragraphs.
use super::AuthoredXmlFragment;

impl AuthoredXmlFragment {
    /// Join independently audited tags at the same source offset.
    /// The assembled part still undergoes full well-formedness validation.
    #[doc(hidden)]
    pub fn append(&mut self, tag: Self) {
        self.bytes.extend(tag.bytes);
    }
}
