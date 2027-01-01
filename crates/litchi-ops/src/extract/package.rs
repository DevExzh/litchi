//! Windows Packager stores the original file in an Ole10Native stream.

use super::{Code, Content, Error, Result};
use litchi_core::detection::utils::{OLE2_SIGNATURE, ZIP_SIGNATURE};

fn archive(bytes: Vec<u8>) -> Content {
    #[cfg(any(feature = "docx", feature = "xlsx", feature = "pptx"))]
    let (bytes, kind) = crate::format::embedded::archive_extension(bytes);
    #[cfg(not(any(feature = "docx", feature = "xlsx", feature = "pptx")))]
    let kind = Some("zip");
    Content {
        bytes,
        name: None,
        kind,
    }
}

pub(crate) fn unpack(mut data: Content) -> Result<Content> {
    if data
        .name
        .as_deref()
        .is_some_and(|name| name.to_ascii_lowercase().ends_with(".bin"))
    {
        data.name = None;
    }
    if data.name.is_none() && data.bytes.starts_with(ZIP_SIGNATURE) {
        return Ok(archive(data.bytes));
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
        if bytes.starts_with(ZIP_SIGNATURE) {
            let file = archive(bytes);
            if file.kind.is_some() {
                return Ok(file);
            }
        }
    }
    data.kind = Some("cfb");
    Ok(data)
}

fn native(mut stream: &[u8]) -> Option<Content> {
    // The outer size may include its own four bytes or exclude trailing
    // padding. Never let the inner file extend into the padding.
    let n = u32::from_le_bytes(stream.split_off(..4)?.try_into().ok()?) as usize;
    if n != stream.len().checked_add(4)? {
        let (body, padding) = stream.split_at_checked(n)?;
        if padding.iter().any(|&b| b != 0) {
            return None;
        }
        stream = body;
    }
    let (bytes, name) = native_body(stream)?;
    Some(Content::new(bytes.to_vec(), Some(&name)))
}

pub(crate) fn native_body(stream: &[u8]) -> Option<(&[u8], String)> {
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
        .unwrap_or_else(|| {
            std::str::from_utf8(label).map_or_else(
                |_| litchi_core::binary::parse_windows1252_string(label),
                str::to_owned,
            )
        });
    Some((bytes, name))
}

#[cfg(all(test, feature = "xlsx"))]
mod tests {
    use super::*;

    #[test]
    fn a_native_workbook_keeps_its_macro_enabled_extension() {
        let book = include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-recorded-macro.xlsm"
        );
        let mut writer = litchi_cfb::OleWriter::new();
        writer.create_stream(&["Package"], book).unwrap();
        let mut out = std::io::Cursor::new(Vec::new());
        writer.write_to(&mut out).unwrap();
        let extracted = unpack(Content::new(out.into_inner(), None)).unwrap();
        assert_eq!(extracted.kind, Some("xlsm"));
        assert!(extracted.bytes == book.as_slice());
    }
}

#[cfg(test)]
#[test]
fn legacy_display_name_and_outer_padding() {
    let body = b"\x02\0caf\xe9.txt\0c:\\old\0\0\0\x03\0\x02\0\0\0a\0\x03\0\0\0abc";
    let mut stream = (body.len() as u32).to_le_bytes().to_vec();
    stream.extend_from_slice(body);
    let data = native(&stream).unwrap();
    assert_eq!(data.name.as_deref(), Some("café.txt"));
    stream.extend_from_slice(&[0; 16]);
    assert_eq!(native(&stream).unwrap().bytes, b"abc");
    stream[4 + body.len()] = b'X';
    assert!(native(&stream).is_none());
    stream.truncate(4 + body.len() - 1);
    assert!(native(&stream).is_none());
}
