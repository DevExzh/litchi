//! The file of an embedded object: how Word, Excel and PowerPoint store it.
//!
//! Office files keep their native bytes. Excel needs an additional wrapper
//! around encrypted Office Open XML. Other files also use a compound
//! file whose `Ole10Native` stream ([MS-OLEDS] 2.3.6) holds its name and its
//! bytes, and opens it with the program that Windows has for the name.

use litchi_core::FileFormat;
use litchi_core::detection::utils::{OLE2_SIGNATURE, ZIP_SIGNATURE};
use litchi_ooxml_common::embedded::ObjectContent;

use crate::error::{Code, Error, Result};

const OBJECT_TYPE: &str = "application/vnd.openxmlformats-officedocument.oleObject";
/// The ProgID of a wrapped file, and its class {0003000C-0000-0000-C000-000000000046}.
const PACKAGE: &str = "Package";
const PACKAGE_CLASS: [u8; 16] = [
    0x0C, 0x00, 0x03, 0x00, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46,
];

/// An Office file type: extension, ProgID, part name and content type.
struct Office(&'static str, &'static str, &'static str, &'static str);

const DOCUMENT: &str = "Microsoft_Word_Document";
const SHEET: &str = "Microsoft_Excel_Worksheet";
const SHOW: &str = "Microsoft_PowerPoint_Presentation";

#[rustfmt::skip]
static OFFICE: &[Office] = &[
    Office("docx", "Word.Document.12", DOCUMENT, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    Office("docm", "Word.DocumentMacroEnabled.12", DOCUMENT, "application/vnd.ms-word.document.macroEnabled.12"),
    Office("dotx", "Word.Document.12", DOCUMENT, "application/vnd.openxmlformats-officedocument.wordprocessingml.template"),
    Office("dotm", "Word.DocumentMacroEnabled.12", DOCUMENT, "application/vnd.ms-word.template.macroEnabled.12"),
    Office("doc", "Word.Document.8", "Microsoft_Word_97-2003_Document", "application/msword"),
    Office("xlsx", "Excel.Sheet.12", SHEET, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    Office("xlsm", "Excel.SheetMacroEnabled.12", SHEET, "application/vnd.ms-excel.sheet.macroEnabled.12"),
    Office("xlsb", "Excel.SheetBinaryMacroEnabled.12", SHEET, "application/vnd.ms-excel.sheet.binary.macroEnabled.12"),
    Office("xltx", "Excel.Sheet.12", SHEET, "application/vnd.openxmlformats-officedocument.spreadsheetml.template"),
    Office("xltm", "Excel.SheetMacroEnabled.12", SHEET, "application/vnd.ms-excel.template.macroEnabled.12"),
    Office("xls", "Excel.Sheet.8", "Microsoft_Excel_97-2003_Worksheet", "application/vnd.ms-excel"),
    Office("pptx", "PowerPoint.Show.12", SHOW, "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
    Office("pptm", "PowerPoint.ShowMacroEnabled.12", SHOW, "application/vnd.ms-powerpoint.presentation.macroEnabled.12"),
    Office("ppsx", "PowerPoint.Show.12", SHOW, "application/vnd.openxmlformats-officedocument.presentationml.slideshow"),
    Office("ppsm", "PowerPoint.ShowMacroEnabled.12", SHOW, "application/vnd.ms-powerpoint.slideshow.macroEnabled.12"),
    Office("potx", "PowerPoint.Show.12", SHOW, "application/vnd.openxmlformats-officedocument.presentationml.template"),
    Office("potm", "PowerPoint.ShowMacroEnabled.12", SHOW, "application/vnd.ms-powerpoint.template.macroEnabled.12"),
    Office("sldx", "PowerPoint.Slide.12", "Microsoft_PowerPoint_Slide", "application/vnd.openxmlformats-officedocument.presentationml.slide"),
    Office("ppt", "PowerPoint.Show.8", "Microsoft_PowerPoint_97-2003_Presentation", "application/vnd.ms-powerpoint"),
];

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

/// What the caller says about the file; each is taken before what the file
/// or its name says.
#[derive(Default)]
pub(super) struct Hints {
    pub(super) source: Option<String>,
    pub(super) content_type: Option<String>,
    pub(super) extension: Option<String>,
    pub(super) package: Option<bool>,
}

/// A file ready to be stored, and the ProgID that opens it.
pub(super) struct Content {
    pub(super) content: ObjectContent,
    pub(super) prog_id: &'static str,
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

pub(super) fn extension(text: &str) -> Result<String> {
    let extension = text.strip_prefix('.').unwrap_or(text);
    if ObjectContent::accepts_extension(extension) {
        Ok(extension.to_ascii_lowercase())
    } else {
        Err(invalid("a file name extension has only letters and digits"))
    }
}

/// Read the file that `hints` names; `None` without one.
pub(super) fn read(hints: &Hints, limit: usize, format: FileFormat) -> Result<Option<Content>> {
    let Some(source) = &hints.source else {
        return Ok(None);
    };
    let bytes = super::picture_source::read(source, limit, format)?.0;
    if bytes.is_empty() {
        return Err(invalid("the file to embed is empty").with_property_wire("src"));
    }
    store(source, bytes, hints, format).map(Some)
}

/// An Office type with a four-letter extension normally contains ZIP
/// bytes. Excel needs a Package when that type contains a compound file.
pub(super) fn protected_office(ext: &str, bytes: &[u8]) -> bool {
    ext.len() == 4 && bytes.starts_with(OLE2_SIGNATURE)
}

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
    // A ZIP signature alone also matches OpenDocument and ordinary archives.
    // Check for an Office main part even when the file has been renamed.
    let probe = zip
        && (format == FileFormat::Xlsx
            || (format == FileFormat::Pptx && hints.package != Some(true)));
    let (bytes, package) = if probe {
        let (bytes, detected) = office_archive(bytes);
        if hints.extension.is_none() && (format == FileFormat::Xlsx || hints.content_type.is_none())
        {
            office = detected.or(office);
        }
        (bytes, detected.is_some())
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
        !package && office.is_some()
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
        });
    }
    let content_type = hints
        .content_type
        .as_deref()
        .or(office.map(|office| office.3))
        .unwrap_or(if package {
            "application/vnd.openxmlformats-officedocument.package"
        } else {
            OBJECT_TYPE
        });
    let extension = hints
        .extension
        .as_deref()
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
    })
}

/// Recover a native attachment's extension without copying its archive.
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
fn readable(bytes: &[u8], compound: bool) -> bool {
    if compound {
        return litchi_cfb::OleFile::open_slice(bytes, Default::default()).is_ok();
    }
    let archive = litchi_opc::phys_pkg::PhysPkgReader::new(bytes, Default::default());
    !matches!(archive, Err(litchi_opc::OpcError::ZipError(_)))
}

/// The compound file in which Windows packages the file `name`.
fn wrap(name: &str, bytes: &[u8]) -> Result<Vec<u8>> {
    // The first names are in the code page of the system; the full ones
    // follow the file as UTF-16.
    let name: String = name.chars().filter(|c| !c.is_control()).collect();
    let plain: String = name
        .chars()
        .map(|c| if c.is_ascii() { c } else { '_' })
        .collect();
    let too_large = || invalid("the file to embed is too large").with_property_wire("src");
    let length = |length: usize| {
        u32::try_from(length)
            .map(u32::to_le_bytes)
            .map_err(|_| too_large())
    };
    let mut body = Vec::with_capacity(bytes.len() + 6 * name.len() + 64);
    body.extend_from_slice(&2_u16.to_le_bytes());
    for _ in 0..2 {
        body.extend_from_slice(plain.as_bytes());
        body.push(0);
    }
    // The object holds a copy of the file, not a link to it.
    body.extend_from_slice(&[0, 0, 3, 0]);
    body.extend_from_slice(&length(plain.len() + 1)?);
    body.extend_from_slice(plain.as_bytes());
    body.push(0);
    body.extend_from_slice(&length(bytes.len())?);
    body.extend_from_slice(bytes);
    let wide: Vec<u16> = name.encode_utf16().collect();
    for _ in 0..3 {
        body.extend_from_slice(&length(wide.len())?);
        body.extend(wide.iter().flat_map(|unit| unit.to_le_bytes()));
    }
    let mut stream = length(body.len())?.to_vec();
    stream.append(&mut body);
    let mut writer = litchi_cfb::OleWriter::new();
    writer.set_root_clsid(PACKAGE_CLASS);
    writer.create_stream_owned(&["\u{1}Ole10Native"], stream)?;
    let mut out = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut out)?;
    Ok(out.into_inner())
}
