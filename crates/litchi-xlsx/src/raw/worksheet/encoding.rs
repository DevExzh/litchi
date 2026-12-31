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
    declared(xml).is_some_and(|name| !name.eq_ignore_ascii_case(b"UTF-8"))
}

pub(crate) fn utf8(xml: &[u8]) -> Result<Cow<'_, [u8]>> {
    if !matches!(xml, [0xff, 0xfe, ..] | [0xfe, 0xff, ..]) {
        return Ok(Cow::Borrowed(xml));
    }
    let mut text = crate::raw::reference_scan::decode_utf16(xml)?;
    if let Some(name) = declared(text.as_bytes())
        && [b"UTF-16".as_slice(), b"UTF-16LE", b"UTF-16BE"]
            .iter()
            .any(|s| name.eq_ignore_ascii_case(s))
        && let Some(start) = memchr::memmem::find(text.as_bytes(), &name)
    {
        text.replace_range(start..start + name.len(), "UTF-8");
    }
    Ok(Cow::Owned(text.into_bytes()))
}
