//! Worksheet dependency scans and rewritten parts use UTF-8 byte offsets.

use crate::error::Result;
use quick_xml::{Reader, events::Event};
use std::borrow::Cow;

fn declared(xml: &[u8]) -> Option<Vec<u8>> {
    let xml = xml.strip_prefix(b"\xef\xbb\xbf").unwrap_or(xml);
    if !xml.starts_with(b"<?xml") || xml.starts_with(br#"<?xml version="1.0" encoding="UTF-8""#) {
        return None;
    }
    let Event::Decl(decl) = Reader::from_reader(xml).read_event().ok()? else {
        return None;
    };
    decl.encoding()?.ok().map(Cow::into_owned)
}

pub(crate) fn unsupported(xml: &[u8]) -> bool {
    if let Some(name) = declared(xml) {
        return !name.eq_ignore_ascii_case(b"UTF-8");
    }
    !xml.starts_with(b"<?xml") && unreadable(xml)
}

// An explicit UTF-8 declaration can be wrong. Check the whole part for
// this defect on demand when reporting the scan.
pub(crate) fn unreadable(xml: &[u8]) -> bool {
    !wide(xml) && std::str::from_utf8(xml).is_err()
}

fn wide(xml: &[u8]) -> bool {
    matches!(
        xml,
        [0xff, 0xfe, ..] | [0xfe, 0xff, ..] | [b'<', 0, b'?', 0, ..] | [0, b'<', 0, b'?', ..]
    )
}

pub(crate) fn utf8(xml: &[u8]) -> Result<Cow<'_, [u8]>> {
    if !wide(xml) {
        return Ok(Cow::Borrowed(xml));
    }
    let little = matches!(xml[0], 0xff | b'<');
    let content = if matches!(xml[0], 0xff | 0xfe) {
        &xml[2..]
    } else {
        xml
    };
    let mut bytes = crate::raw::reference_scan::decode_utf16(content, little)?.into_bytes();
    if let Some(name) = declared(&bytes)
        && [b"UTF-16".as_slice(), b"UTF-16LE", b"UTF-16BE"]
            .iter()
            .any(|s| name.eq_ignore_ascii_case(s))
        && let Some(start) = memchr::memmem::find(&bytes, &name)
    {
        // Every recognized spelling is longer than UTF-8. Close the gap
        // in the decoded buffer without allocating another copy.
        let end = start + b"UTF-8".len();
        bytes[start..end].copy_from_slice(b"UTF-8");
        bytes.copy_within(start + name.len().., end);
        bytes.truncate(bytes.len() - (name.len() - b"UTF-8".len()));
    }
    Ok(Cow::Owned(bytes))
}
