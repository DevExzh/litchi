//! The legacy Word releases the reader presents through the Word 97 model.

/// The release family and version that wrote a document older than
/// Word 97, which the reader lowers into the Word 97 model and keeps
/// read-only.
///
/// Its [`std::fmt::Display`] form is the release's user-facing name, such
/// as "Word for Windows 2.0", "Word 95" or "Word for DOS".
///
/// ```no_run
/// use litchi_doc::{LegacyVersion, Package};
///
/// let package = Package::open("memo.doc")?;
/// if let Some(version) = package.document().legacy_version() {
///     println!("written by {version}");
/// }
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LegacyVersion {
    /// A Word for Windows 2.0 flat file or a Word 6.0 or Word 95 compound
    /// file; see [`crate::word6`].
    Word6(crate::word6::Version),
    /// A Word for MS-DOS flat file; see [`crate::write`].
    Write(crate::write::Version),
}

impl LegacyVersion {
    /// The release's name.
    #[must_use]
    pub const fn name(self) -> &'static str {
        match self {
            Self::Word6(version) => version.name(),
            Self::Write(version) => version.name(),
        }
    }
}

impl std::fmt::Display for LegacyVersion {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(self.name())
    }
}

impl From<crate::word6::Version> for LegacyVersion {
    fn from(version: crate::word6::Version) -> Self {
        Self::Word6(version)
    }
}

impl From<crate::write::Version> for LegacyVersion {
    fn from(version: crate::write::Version) -> Self {
        Self::Write(version)
    }
}
