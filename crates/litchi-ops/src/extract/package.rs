//! Windows Packager stores the original file in an Ole10Native stream.

use super::{Code, Content, Error, Result};
use litchi_core::detection::utils::OLE2_SIGNATURE;

pub(super) fn unpack(mut data: Content) -> Result<Content> {
    if data
        .name
        .as_deref()
        .is_some_and(|name| name.to_ascii_lowercase().ends_with(".bin"))
    {
        data.name = None;
    }
    if !data.bytes.starts_with(OLE2_SIGNATURE) {
        return Ok(data);
    }
    let mut ole =
        litchi_cfb::OleFile::open_slice(&data.bytes, Default::default()).map_err(super::damaged)?;
    if ole.root_entry().is_some_and(|root| {
        root.clsid
            .eq_ignore_ascii_case("0003000C-0000-0000-C000-000000000046")
    }) {
        let stream = ole
            .open_stream(&["\u{1}Ole10Native"])
            .map_err(super::damaged)?;
        return native(&stream).ok_or_else(|| {
            Error::new(
                Code::CorruptFile,
                "the embedded Package has an invalid file length or header",
            )
        });
    }
    // Identify the host in the directory we already have. A stream named
    // Package in a native Office document belongs to that document.
    #[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
    if let Some(format) = crate::detect::ole2::classify_host_stream(|name| ole.exists(&[name])) {
        data.kind = Some(crate::schema::format_name(format));
        return Ok(data);
    }
    if ole.exists(&["Package"]) {
        let bytes = ole.open_stream(&["Package"]).map_err(super::damaged)?;
        #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
        if let Some(format) = crate::detect::ooxml::detect_zip_format(&bytes, &Default::default()) {
            return Ok(Content {
                bytes,
                name: None,
                kind: Some(crate::schema::format_name(format)),
            });
        }
        #[cfg(not(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")))]
        if bytes.starts_with(litchi_core::detection::utils::ZIP_SIGNATURE) {
            return Ok(Content {
                bytes,
                name: None,
                kind: Some("zip"),
            });
        }
    }
    data.kind = Some("cfb");
    Ok(data)
}

fn native(mut stream: &[u8]) -> Option<Content> {
    fn length(s: &mut &[u8]) -> Option<usize> {
        Some(u32::from_le_bytes(s.split_off(..4)?.try_into().ok()?) as usize)
    }
    fn string<'a>(s: &mut &'a [u8]) -> Option<&'a [u8]> {
        let n = s.iter().position(|&b| b == 0)?;
        s.split_off(..n + 1)?.get(..n)
    }
    fn wide(s: &mut &[u8]) -> Option<String> {
        let n = length(s)?.checked_mul(2)?;
        let bytes = s.split_off(..n)?;
        (n <= 4096).then(|| {
            String::from_utf16_lossy(
                &bytes
                    .chunks_exact(2)
                    .map(|p| u16::from_le_bytes([p[0], p[1]]))
                    .collect::<Vec<_>>(),
            )
        })
    }
    let n = length(&mut stream)?;
    if n != stream.len() {
        return None;
    }
    let mut body = stream.strip_prefix(&[2, 0])?;
    let label = string(&mut body)?;
    string(&mut body)?; // The original path need never leave the document.
    body = body.strip_prefix(&[0, 0, 3, 0])?;
    let len = length(&mut body)?;
    body.split_off(..len)?;
    let size = length(&mut body)?;
    let bytes = body.split_off(..size)?;
    // Newer Packager versions append the temporary path, display name
    // and source path in UTF-16, in that order.
    let name = wide(&mut body)
        .and_then(|_| wide(&mut body))
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| String::from_utf8_lossy(label).into_owned());
    Some(Content::new(bytes.to_vec(), Some(&name)))
}
