//! Only the main part changes type when making a document from a template.

use super::{Code, Error, File, FileFormat, Flavor, Result};
use litchi_opc::{OpcPackage, constants::content_type as ct};

struct Kind {
    format: FileFormat,
    template: &'static str,
    document: &'static str,
    template_type: &'static str,
    document_type: &'static str,
}

impl Kind {
    const fn new(
        format: FileFormat,
        template: &'static str,
        document: &'static str,
        template_type: &'static str,
        document_type: &'static str,
    ) -> Self {
        Self {
            format,
            template,
            document,
            template_type,
            document_type,
        }
    }
}

static KINDS: &[Kind] = &[
    Kind::new(
        FileFormat::Docx,
        "dotx",
        "docx",
        ct::WML_TEMPLATE_MAIN,
        ct::WML_DOCUMENT_MAIN,
    ),
    Kind::new(
        FileFormat::Docx,
        "dotm",
        "docm",
        ct::WML_TEMPLATE_MACRO_MAIN,
        ct::WML_DOCUMENT_MACRO_MAIN,
    ),
    Kind::new(
        FileFormat::Xlsx,
        "xltx",
        "xlsx",
        ct::SML_TEMPLATE_MAIN,
        ct::SML_SHEET_MAIN,
    ),
    Kind::new(
        FileFormat::Xlsx,
        "xltm",
        "xlsm",
        ct::SML_TEMPLATE_MACRO_MAIN,
        ct::SML_SHEET_MACRO_MAIN,
    ),
    Kind::new(
        FileFormat::Pptx,
        "potx",
        "pptx",
        ct::PML_TEMPLATE_MAIN,
        ct::PML_PRESENTATION_MAIN,
    ),
    Kind::new(
        FileFormat::Pptx,
        "potm",
        "pptm",
        ct::PML_TEMPLATE_MACRO_MAIN,
        ct::PML_PRES_MACRO_MAIN,
    ),
];

#[cfg(any(feature = "docx", feature = "pptx"))]
pub(crate) fn template_info(
    content_type: &str,
    rels: &litchi_opc::Relationships,
) -> (Option<&'static str>, bool) {
    let ext = KINDS
        .iter()
        .find(|kind| kind.template_type == content_type)
        .map(|kind| kind.template);
    let vba = ext.is_some_and(|name| name.ends_with('m'))
        && rels
            .iter()
            .any(|rel| rel.reltype() == litchi_opc::constants::relationship_type::VBA_PROJECT);
    // The main part type determines the required suffix, even when a
    // macro-enabled document does not yet contain a project.
    let required = ext.or_else(|| match content_type {
        ct::WML_DOCUMENT_MACRO_MAIN => Some("docm"),
        ct::PML_PRES_MACRO_MAIN => Some("pptm"),
        ct::PML_SLIDESHOW_MACRO_MAIN => Some("ppsm"),
        _ => None,
    });
    (required, vba)
}

pub(crate) fn blank(
    mut package: OpcPackage,
    format: FileFormat,
    flavor: Flavor,
) -> Result<OpcPackage> {
    let kind = KINDS
        .iter()
        .find(|kind| {
            kind.format == format
                && kind.template.ends_with('m') == (flavor == Flavor::MacroTemplate)
        })
        .expect("template kind for each OOXML creator");
    let name = package.main_document_part()?.partname().clone();
    package
        .get_part_mut(&name)?
        .set_content_type(kind.template_type.to_owned())?;
    Ok(package)
}

// A compound file may be a protected OOXML package or a binary document
// with the wrong extension. It may also contain an embedded ZIP, so
// identify the outer container before looking for an OPC directory.
fn compound_error(path: &std::path::Path) -> Option<Error> {
    #[cfg(any(unix, windows))]
    let names = litchi_cfb::scan_root_stream_names_at(
        std::sync::Arc::new(litchi_core::FileSource::open(path).ok()?),
        Default::default(),
    )
    .ok()?;
    #[cfg(not(any(unix, windows)))]
    let names = litchi_cfb::scan_root_stream_names(
        &mut litchi_core::source::open_regular_file(path).ok()?,
        Default::default(),
    )
    .ok()?;
    let has = |key: &str| {
        names
            .iter()
            .any(|n| litchi_cfb::directory_names_equal(n, key))
    };
    if has("EncryptionInfo") && has("EncryptedPackage") {
        return Some(Error::locked(crate::open::ooxml_format_for_extension(path)));
    }
    #[cfg(any(feature = "doc", feature = "xls", feature = "ppt"))]
    if let Some(format) = crate::detect::ole2::classify_host_stream(has) {
        return Some(
            Error::new(
                Code::InvalidArgument,
                format!("the {format:?} file is not an Office Open XML template"),
            )
            .with_format(format)
            .with_suggestion("save the template in Office as DOTX, XLTX or POTX first"),
        );
    }
    None
}

impl File {
    /// Create a document from an unencrypted, unsigned Office Open XML template.
    /// Returns the new file without an origin and its required extension, including
    /// the macro-enabled suffix when the source allows macros.
    ///
    /// # Errors
    ///
    /// Fails if the template cannot be opened or changing its main part type
    /// would invalidate a signature.
    pub fn from_template(path: &std::path::Path) -> Result<(Self, &'static str)> {
        if path
            .extension()
            .and_then(|ext| ext.to_str())
            .is_some_and(|ext| ext.len() == 3 && Flavor::template_for_extension(ext).is_some())
        {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "binary templates cannot be instantiated here",
            )
            .with_suggestion("save the template in Office as DOTX, XLTX or POTX first"));
        }
        if let Some(error) = compound_error(path) {
            return Err(error);
        }
        let mut package = OpcPackage::open(path, litchi_opc::SourceLimits::default())?;
        let main = package.main_document_part()?;
        let kind = KINDS
            .iter()
            .find(|kind| kind.template_type == main.content_type())
            .ok_or_else(|| {
                Error::new(
                    Code::InvalidArgument,
                    "expected a Word, Excel or PowerPoint OOXML template",
                )
            })?;
        if package.is_signed() {
            return Err(Error::signed(kind.format));
        }
        let name = main.partname().clone();
        let limits = package.read_limits();
        let original = package.source_content_types(limits)?;
        let update = litchi_opc::ContentTypeEdit {
            part_name: &name,
            content_type: kind.document_type,
        };
        let removals = if original.has_part_override(&name) {
            std::slice::from_ref(&name)
        } else {
            &[]
        };
        let updated = original
            .plan_edit(&[update], removals, limits)?
            .materialize(limits)?;
        package.try_replace_content_types(original.bytes(), &updated, limits)?;
        package
            .get_part_mut(&name)?
            .set_content_type(kind.document_type.to_owned())?;
        let file = crate::open::ooxml_from_eager_package_with_origin(
            kind.format,
            package,
            &crate::OpenOptions::new(),
            None,
        )?;
        Ok((file, kind.document))
    }
}
