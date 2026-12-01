//! The Word for Windows 2.0 or Word 6.0/95 origin of a lowered document.

use super::prelude::*;
use crate::word6::{Omission, Version};

impl Document {
    /// The Word for Windows 2.0 or Word 6.0/95 release that wrote this
    /// document, or `None` for a Word 97 or later document.
    ///
    /// Such a document reads through the same model as any other;
    /// [`Self::word6_omissions`] lists what it could not carry.
    ///
    /// ```no_run
    /// use litchi_doc::Package;
    ///
    /// let package = Package::open("memo.doc")?;
    /// if let Some(version) = package.document().word_version() {
    ///     println!("written by {version}");
    /// }
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    #[must_use]
    pub fn word_version(&self) -> Option<Version> {
        self.0.word_version
    }

    /// The Word for Windows 2.0 or Word 6.0/95 features this document uses
    /// that the document model does not carry, in the order they were met.
    /// Empty for a Word 97 or later document. Each entry is also a
    /// [`crate::Defect::Word6`] entry of [`Self::tolerance_report`].
    #[must_use]
    pub fn word6_omissions(&self) -> &[Omission] {
        &self.0.word6_omissions
    }
}
