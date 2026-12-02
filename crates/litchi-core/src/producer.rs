//! The producer identity litchi writes into the documents it authors.
//!
//! Every newly authored document names litchi as its producer through these
//! constants: the OOXML `Application` extended property, the OLE
//! `SummaryInformation` application name, the ODF `meta:generator` element
//! and the RTF `\generator` destination. Saving an opened document keeps the
//! producer fields it already carries; only new output uses these values.
//!
//! The version is the crate version, so a release bump updates every
//! producer string at once.

/// The producer name, for fields that carry an application name without a
/// version (the OOXML `Application` extended property and the OLE
/// `SummaryInformation` application name).
pub const NAME: &str = "litchi";

/// The litchi release that wrote the document.
pub const VERSION: &str = env!("CARGO_PKG_VERSION");

/// The producer name and version as `name/version`, for fields that
/// conventionally carry both (the ODF `meta:generator` element and the RTF
/// `\generator` destination).
pub const NAME_AND_VERSION: &str = concat!("litchi/", env!("CARGO_PKG_VERSION"));

#[cfg(test)]
mod tests {
    use super::{NAME, NAME_AND_VERSION, VERSION};

    #[test]
    fn name_and_version_joins_the_parts() {
        assert_eq!(NAME_AND_VERSION, format!("{NAME}/{VERSION}"));
        assert!(!VERSION.is_empty());
    }
}
