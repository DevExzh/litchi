//! The legacy release a lowered document was written by.

use super::prelude::*;
use crate::LegacyVersion;

impl Document {
    /// The release that wrote a document older than Word 97 (Word for
    /// Windows 2.0, Word 6.0, Word 95 or Word for MS-DOS), or `None` for a Word 97 or later
    /// document. Such a document is read-only.
    #[must_use]
    pub fn legacy_version(&self) -> Option<LegacyVersion> {
        self.0
            .word_version
            .map(LegacyVersion::from)
            .or_else(|| self.0.write_version.map(LegacyVersion::from))
    }

    /// The document properties a lowered flat file stores outside any
    /// property-set stream, such as a Word for MS-DOS summary sheet.
    pub(crate) fn lowered_metadata(&self) -> Option<&Arc<litchi_core::Metadata>> {
        self.0.lowered_metadata.as_ref()
    }
}
