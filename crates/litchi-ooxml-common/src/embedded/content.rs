//! Embedded content and its part name.

use litchi_core::detection::utils::{OLE2_SIGNATURE, ZIP_SIGNATURE};
use litchi_opc::constants::content_type::OFC_OLE_OBJECT;

use super::OFFICE;

/// The preview of an object without one: a frame with a page in it, which
/// Word replaces when the object is opened.
pub const PLACEHOLDER: &[u8] = include_bytes!("placeholder.png");

/// What an embedded object holds: the bytes of its part, and how the part
/// is named and typed.
#[derive(Debug, Clone)]
pub struct ObjectContent {
    payload: Vec<u8>,
    package: bool,
    content_type: String,
    stem: String,
    extension: String,
}

impl ObjectContent {
    /// A verbatim part supplied with a ProgID and no file name. Use the
    /// program's default Office file type for a recognized container.
    /// Opaque object data keeps the generic binary part name and type.
    #[must_use]
    pub fn for_program(prog_id: &str, payload: Vec<u8>) -> Self {
        if (payload.starts_with(OLE2_SIGNATURE) || payload.starts_with(ZIP_SIGNATURE))
            && let Some(office) = OFFICE
                .iter()
                .find(|office| office.1.eq_ignore_ascii_case(prog_id))
        {
            return Self::package(payload, office.3, office.0).with_stem(office.2);
        }
        Self {
            package: false,
            ..Self::compound_file(payload, OFC_OLE_OBJECT, "bin")
        }
    }

    /// An Office Open XML file such as a workbook. Word writers package
    /// compound files with an Office Open XML type in a Windows `Package`.
    /// PowerPoint keeps the original compound storage.
    #[must_use]
    pub fn package(payload: Vec<u8>, content_type: &str, extension: &str) -> Self {
        Self {
            // Word and PowerPoint use the stored container for dispatch.
            // A protected workbook keeps its name and MIME type, but has
            // compound storage like a legacy workbook.
            package: payload.starts_with(ZIP_SIGNATURE),
            payload,
            content_type: content_type.to_owned(),
            stem: "package".to_owned(),
            extension: extension.to_owned(),
        }
    }

    /// A compound file: an older Office file, or the storage of an object.
    #[must_use]
    pub fn compound_file(payload: Vec<u8>, content_type: &str, extension: &str) -> Self {
        Self {
            stem: "oleObject".to_owned(),
            ..Self::package(payload, content_type, extension)
        }
    }

    /// Name the part `stem` (`Microsoft_Excel_Worksheet`), with a number
    /// when the name is taken.
    #[must_use]
    pub fn with_stem(mut self, stem: &str) -> Self {
        stem.clone_into(&mut self.stem);
        self
    }

    /// Whether an embedded part can have this content type.
    ///
    /// ```
    /// use litchi_ooxml_common::embedded::ObjectContent;
    ///
    /// assert!(ObjectContent::accepts_content_type("application/vnd.ms-excel"));
    /// assert!(!ObjectContent::accepts_content_type("spreadsheet"));
    /// ```
    #[must_use]
    pub fn accepts_content_type(content_type: &str) -> bool {
        // The XML parts of a document are typed so; an embedded file must
        // not be read as one.
        !content_type.ends_with("+xml")
            && content_type
                .split_once('/')
                .is_some_and(|(kind, subtype)| word(kind, "-+.") && word(subtype, "-+._"))
    }

    /// Whether an embedded part can have this file name extension (`xlsx`).
    ///
    /// ```
    /// use litchi_ooxml_common::embedded::ObjectContent;
    ///
    /// assert!(ObjectContent::accepts_extension("xls"));
    /// assert!(!ObjectContent::accepts_extension("../xls"));
    /// ```
    #[must_use]
    pub fn accepts_extension(extension: &str) -> bool {
        // A `.rels` part holds relationships.
        word(extension, "") && !extension.eq_ignore_ascii_case("rels")
    }

    /// The original bytes of the part.
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.payload
    }

    /// Whether the relationship is a package relationship.
    #[must_use]
    pub const fn is_package(&self) -> bool {
        self.package
    }

    /// Relationship type for a Transitional OOXML part.
    #[must_use]
    pub const fn relationship_type(&self) -> &'static str {
        use litchi_opc::constants::relationship_type as rt;
        if self.is_package() {
            rt::PACKAGE
        } else {
            rt::OLE_OBJECT
        }
    }

    /// Media type of the embedded part.
    #[must_use]
    pub fn content_type(&self) -> &str {
        &self.content_type
    }

    /// The part name before its number and extension.
    #[must_use]
    pub fn stem(&self) -> &str {
        &self.stem
    }

    /// File extension without a leading dot.
    #[must_use]
    pub fn extension(&self) -> &str {
        &self.extension
    }

    /// Whether the content type and part name can be used in the package.
    #[must_use]
    pub fn is_valid(&self) -> bool {
        Self::accepts_content_type(&self.content_type)
            && Self::accepts_extension(&self.extension)
            && word(&self.stem, "-_")
    }
}

/// Whether `text` is made of 1 to 127 letters, digits and `extra`.
fn word(text: &str, extra: &str) -> bool {
    (1..128).contains(&text.len())
        && text
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || extra.contains(c))
}

/// Whether `prog_id` can name a program: at most 39 letters, digits, `.`,
/// `_` and `-`, not starting with a digit.
///
/// ```
/// use litchi_ooxml_common::embedded::is_prog_id;
///
/// assert!(is_prog_id("Excel.Sheet.12"));
/// assert!(!is_prog_id("Excel Sheet"));
/// ```
#[must_use]
pub fn is_prog_id(prog_id: &str) -> bool {
    (1..=39).contains(&prog_id.len())
        && !prog_id.starts_with(|c: char| c.is_ascii_digit())
        && prog_id
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || matches!(c, '.' | '_' | '-'))
}
