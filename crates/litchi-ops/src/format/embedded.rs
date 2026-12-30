//! The file of an embedded object: how Word, Excel and PowerPoint store it.
//!
//! Word and Excel need a Windows Package for compound files identified as
//! Office Open XML. PowerPoint keeps those bytes in a native object. A
//! Package stores the file name and original bytes in its `Ole10Native` stream.

#[cfg(feature = "ppt")]
pub(crate) mod ppt;

#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
use litchi_core::FileFormat;
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
use litchi_core::detection::utils::{OLE2_SIGNATURE, ZIP_SIGNATURE};
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
use litchi_ooxml_common::embedded::ObjectContent;
use litchi_ooxml_common::embedded::{OFFICE, Office};

use crate::error::{Code, Error, Result};

#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
const OBJECT_TYPE: &str = "application/vnd.openxmlformats-officedocument.oleObject";
/// The ProgID of a wrapped file.
const PACKAGE: &str = "Package";

/// Whether a file from a dump is one that [`store`] keeps as it is: of the
/// type that its extension and content type say, and with a directory that
/// can be read. Like there, what the file holds is its owner's business; Word
/// does not load it with the document. Files with macros stay out.
#[cfg(any(feature = "docx", feature = "xlsx"))]
pub(super) fn admits(ext: &str, content_type: &str, bytes: &[u8]) -> bool {
    let known = if ext == "bin" {
        content_type == OBJECT_TYPE
    } else {
        let mut plain = OFFICE
            .iter()
            .filter(|o| o.0.len() == 3 || o.0.ends_with('x'));
        plain.any(|o| o.0 == ext && o.3 == content_type)
    };
    let compound = bytes.starts_with(OLE2_SIGNATURE);
    known
        && (compound || ext.len() == 4 && bytes.starts_with(ZIP_SIGNATURE))
        && readable(bytes, compound)
}

/// File properties supplied by the caller. Word uses a recognized Office
/// archive's main part to determine its media type and extension.
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
#[derive(Default)]
pub(super) struct Hints {
    pub(super) source: Option<String>,
    #[cfg(feature = "docx")]
    pub(super) word_program: Option<String>,
    pub(super) content_type: Option<String>,
    pub(super) extension: Option<String>,
    pub(super) package: Option<bool>,
}

/// A file ready to be stored, and the ProgID that opens it.
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
pub(super) struct Content {
    pub(super) content: ObjectContent,
    pub(super) prog_id: &'static str,
    /// A native package can have compound storage, as with an encrypted workbook.
    #[cfg(feature = "pptx")]
    pub(super) keep_source_name: bool,
}

fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
}

#[cfg(any(feature = "docx", feature = "pptx"))]
pub(super) fn content_type(text: &str) -> Result<String> {
    if ObjectContent::accepts_content_type(text) {
        Ok(text.to_owned())
    } else {
        Err(invalid(
            "an object's content type is a media type such as application/vnd.ms-excel",
        ))
    }
}

#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
pub(super) fn extension(text: &str) -> Result<String> {
    let extension = text.strip_prefix('.').unwrap_or(text);
    if ObjectContent::accepts_extension(extension) {
        Ok(extension.to_ascii_lowercase())
    } else {
        Err(invalid("a file name extension has only letters and digits"))
    }
}

/// Read the file that `hints` names; `None` without one.
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
pub(super) fn read(hints: &Hints, limit: usize, format: FileFormat) -> Result<Option<Content>> {
    let Some(source) = &hints.source else {
        return Ok(None);
    };
    let input = super::picture_source::read(source, limit, format)?;
    let bytes = input.0;
    if bytes.is_empty() {
        return Err(invalid("the file to embed is empty").with_property_wire("src"));
    }
    // Decide before validating a native file. Word can carry even a damaged
    // compound file as an opaque attachment.
    #[cfg(feature = "docx")]
    if format == FileFormat::Docx
        && (bytes.starts_with(OLE2_SIGNATURE) || hints.word_program.is_some())
    {
        let name = (!source.starts_with("data:"))
            .then(|| std::path::Path::new(source).file_name())
            .flatten()
            .and_then(|name| name.to_str());
        if let Some(content) = litchi_docx::object::package_compound_file(
            &bytes,
            name,
            hints.extension.as_deref().unwrap_or_default(),
            hints
                .content_type
                .as_deref()
                .or(input.1)
                .unwrap_or_default(),
            hints.word_program.as_deref().unwrap_or_default(),
        )? {
            return Ok(Some(Content {
                content,
                prog_id: PACKAGE,
                #[cfg(feature = "pptx")]
                keep_source_name: false,
            }));
        }
    }
    store(source, bytes, hints, format).map(Some)
}

/// An Office type with a four-letter extension normally contains ZIP
/// bytes. Excel needs a Package when that type contains a compound file.
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
pub(super) fn protected_office(ext: &str, bytes: &[u8]) -> bool {
    ext.len() == 4 && bytes.starts_with(OLE2_SIGNATURE)
}

#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
fn store(source: &str, bytes: Vec<u8>, hints: &Hints, format: FileFormat) -> Result<Content> {
    // A data URI states its type; a path has a name with an extension.
    let (name, stated) = match source.strip_prefix("data:") {
        Some(rest) => {
            let end = rest.find([';', ',']).unwrap_or(rest.len());
            (None, Some(rest[..end].to_owned()))
        },
        None => {
            let name = std::path::Path::new(source).file_name();
            (name.map(|name| name.to_string_lossy().into_owned()), None)
        },
    };
    let stated = hints.content_type.clone().or(stated);
    let extension = hints.extension.clone().or_else(|| {
        let name = std::path::Path::new(name.as_deref()?);
        Some(name.extension()?.to_str()?.to_ascii_lowercase())
    });
    let mut office = OFFICE.iter().find(|office| match (&extension, &stated) {
        (Some(extension), _) => office.0 == extension,
        (None, Some(stated)) => office.3.eq_ignore_ascii_case(stated),
        (None, None) => false,
    });
    let compound = bytes.starts_with(OLE2_SIGNATURE);
    let zip = bytes.starts_with(ZIP_SIGNATURE);
    let mut part_hints = Some(hints);
    // A ZIP signature alone also matches OpenDocument and ordinary archives.
    // Check for an Office main part even when the file has been renamed.
    let explicit_package = format == FileFormat::Docx && hints.package == Some(true);
    let probe = zip
        && (format == FileFormat::Xlsx
            || (format == FileFormat::Docx && hints.package != Some(false))
            || (format == FileFormat::Pptx && hints.package != Some(true)));
    let (bytes, package) = if probe {
        let (bytes, detected) = office_archive(bytes);
        if hints.extension.is_none() && (format == FileFormat::Xlsx || hints.content_type.is_none())
        {
            office = detected.or(office);
        }
        // Word can drop the object on save if the program, extension and
        // media type do not all describe the detected archive.
        if format == FileFormat::Docx
            && let Some(native) = detected
        {
            office = Some(native);
            part_hints = None;
        }
        (bytes, detected.is_some() || explicit_package)
    } else {
        let package = !(format == FileFormat::Xlsx && compound)
            && hints
                .package
                .unwrap_or_else(|| office.is_some_and(|office| office.0.len() == 4));
        (bytes, package)
    };
    if package && !compound && !zip {
        return Err(
            invalid("the file to embed is not the Office file that its type says")
                .with_property_wire("src"),
        );
    }
    // A compound file that is no Office file is stored as it is only when it
    // is said to be the part of an object: `.msg` files are compound files.
    let object_part = hints.package == Some(false)
        || extension.as_deref() == Some("bin")
        || stated
            .as_deref()
            .is_some_and(|stated| stated.eq_ignore_ascii_case(OBJECT_TYPE));
    let raw = compound && (office.is_some() || object_part);
    // A successful catalog probe already checked the directory. Preserve
    // errors for damaged Office files but allow opaque attachments as-is.
    let check_directory = if probe {
        (!package && office.is_some()) || explicit_package
    } else {
        package || raw
    };
    if check_directory && !readable(&bytes, compound) {
        return Err(
            invalid("the file to embed is damaged: its directory cannot be read")
                .with_property_wire("src"),
        );
    }
    // Excel opens a native encrypted OOXML storage but cannot save its
    // host workbook. A named Package preserves that storage intact.
    let protected =
        format == FileFormat::Xlsx && office.is_some_and(|o| protected_office(o.0, &bytes));
    if protected || (!package && !raw) {
        let suffix = extension
            .as_deref()
            .or_else(|| office.map(|o| o.0))
            .unwrap_or("bin");
        let name = name.unwrap_or_else(|| format!("embedded.{suffix}"));
        return Ok(Content {
            content: ObjectContent::compound_file(wrap(&name, &bytes)?, OBJECT_TYPE, "bin"),
            prog_id: PACKAGE,
            #[cfg(feature = "pptx")]
            keep_source_name: false,
        });
    }
    let content_type = part_hints
        .and_then(|h| h.content_type.as_deref())
        .or(office.map(|office| office.3))
        .unwrap_or(if package {
            "application/vnd.openxmlformats-officedocument.package"
        } else {
            OBJECT_TYPE
        });
    let extension = part_hints
        .and_then(|h| h.extension.as_deref())
        .or(office.map(|office| office.0))
        .unwrap_or("bin");
    let mut content = if package {
        ObjectContent::package(bytes, content_type, extension)
    } else {
        ObjectContent::compound_file(bytes, content_type, extension)
    };
    if let Some(office) = office {
        content = content.with_stem(office.2);
    }
    Ok(Content {
        content,
        prog_id: office.map_or(PACKAGE, |office| office.1),
        #[cfg(feature = "pptx")]
        keep_source_name: package,
    })
}

/// Recover a native attachment's extension without copying its archive.
#[cfg(any(feature = "docx", feature = "xlsx", feature = "pptx"))]
pub(crate) fn archive_extension(bytes: Vec<u8>) -> (Vec<u8>, Option<&'static str>) {
    let (bytes, ty) = office_archive(bytes);
    (bytes, ty.map(|office| office.0))
}

/// Use the same source-backed catalog as opening an in-memory document.
/// An unrelated part with an Office content type is not the main document.
fn office_archive(bytes: Vec<u8>) -> (Vec<u8>, Option<&'static Office>) {
    use std::sync::Arc;

    let shared = Arc::new(bytes);
    let office = litchi_opc::SourceBackedPackage::from_shared_vec(
        Arc::clone(&shared),
        Default::default(),
        Default::default(),
    )
    .ok()
    .and_then(|package| {
        let part = package.main_document_part().ok()?;
        let ty = part.content_type();
        #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
        crate::detect::ooxml::format_for_main_content_type(ty)?;
        // A ZIP part's media type omits the main-part suffix. Macro-enabled
        // packages use .12 instead, with a distinct Word template spelling.
        let ty = ty.to_ascii_lowercase();
        let stem = ty.trim_end_matches("+xml").trim_end_matches(".main");
        let stem = if stem.ends_with("macroenabledtemplate") {
            stem.trim_end_matches("template")
        } else {
            stem
        };
        OFFICE
            .iter()
            .find(|o| o.3.trim_end_matches(".12").eq_ignore_ascii_case(stem))
    });
    (Arc::unwrap_or_clone(shared), office)
}

/// Whether the directory of an Office file can be read. Word shows only the
/// picture of an object whose file it cannot open.
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx"))]
fn readable(bytes: &[u8], compound: bool) -> bool {
    if compound {
        return litchi_cfb::OleFile::open_slice(bytes, Default::default()).is_ok();
    }
    let archive = litchi_opc::phys_pkg::PhysPkgReader::new(bytes, Default::default());
    !matches!(archive, Err(litchi_opc::OpcError::ZipError(_)))
}

fn wrap(name: &str, bytes: &[u8]) -> Result<Vec<u8>> {
    Ok(litchi_cfb::OleWriter::package_file(name, bytes)?)
}
