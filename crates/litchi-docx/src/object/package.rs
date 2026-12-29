//! File storage for Word embedded objects.

use litchi_cfb::{OleFile, OleWriter};
use litchi_core::detection::utils::OLE2_SIGNATURE;
use litchi_ooxml_common::embedded::{OFFICE, ObjectContent};
use litchi_opc::constants::content_type::OFC_OLE_OBJECT;

use crate::{Error, Result};

/// Prepare the Windows `Package` that Word needs for compound files
/// identified as Office Open XML by name, extension, media type or ProgID.
/// Pass a base file name when available. Otherwise the file gets a neutral
/// name such as `embedded.xlsx`. Use the returned part with ProgID `Package`.
/// Returns `None` for files that need no wrapping.
///
/// # Errors
///
/// Returns an error if the compound file cannot be packaged.
pub fn package_compound_file(
    bytes: &[u8],
    name: Option<&str>,
    extension: &str,
    media_type: &str,
    prog_id: &str,
) -> Result<Option<ObjectContent>> {
    if !bytes.starts_with(OLE2_SIGNATURE) {
        return Ok(None);
    }
    let suffix = name
        .and_then(|s| s.rsplit_once('.'))
        .map_or("", |(_, ext)| ext);
    let office = OFFICE.iter().find(|o| {
        o.0.len() == 4
            && (o.0.eq_ignore_ascii_case(extension)
                || o.0.eq_ignore_ascii_case(suffix)
                || o.3.eq_ignore_ascii_case(media_type)
                || o.1.eq_ignore_ascii_case(prog_id))
    });
    // Even a damaged container can be kept as a file. Only a readable
    // directory can identify an existing Package or a protected .bin.
    let file = OleFile::open_slice(bytes, Default::default()).ok();
    let encrypted = file
        .as_ref()
        .is_some_and(|f| f.exists(&["EncryptedPackage"]));
    let payload = if file.is_some_and(is_package) {
        // Only the Package handler understands the named file stream.
        bytes.to_vec()
    } else if office.is_none() && !prog_id.eq_ignore_ascii_case("Package") && !encrypted {
        return Ok(None);
    } else {
        let fallback;
        let name = match name {
            Some(name) => name,
            None => {
                let ext = office.map_or(extension, |o| o.0);
                let ext = if ObjectContent::accepts_extension(ext) {
                    ext
                } else {
                    "bin"
                };
                fallback = format!("embedded.{ext}");
                &fallback
            },
        };
        OleWriter::package_file(name, bytes).map_err(|error| {
            Error::InvalidFormat(format!("cannot package the embedded file: {error}"))
        })?
    };
    Ok(Some(ObjectContent::compound_file(
        payload,
        OFC_OLE_OBJECT,
        "bin",
    )))
}

// Other OLE classes also use Ole10Native. Require the Package class and
// the named stream header before reusing the storage without wrapping.
fn is_package(mut file: OleFile<std::io::Cursor<&[u8]>>) -> bool {
    const STREAM: &[&str] = &["\u{1}Ole10Native"];
    if !file.root_entry().is_some_and(|root| {
        root.clsid
            .eq_ignore_ascii_case("0003000C-0000-0000-C000-000000000046")
    }) {
        return false;
    }
    let mut prefix = [0; 7];
    file.read_stream_range(STREAM, 0, &mut prefix).is_ok()
        && prefix[4..6] == [2, 0]
        && prefix[6] != 0
        && file.stream_len(STREAM).is_ok_and(|len| {
            len == 4 + u64::from(u32::from_le_bytes([
                prefix[0], prefix[1], prefix[2], prefix[3],
            ]))
        })
}

pub(crate) fn prepare(content: &ObjectContent, prog_id: &str) -> Result<Option<ObjectContent>> {
    package_compound_file(
        content.bytes(),
        None,
        content.extension(),
        content.content_type(),
        prog_id,
    )
}
