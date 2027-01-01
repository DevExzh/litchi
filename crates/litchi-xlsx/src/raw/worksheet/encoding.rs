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

#[derive(Clone, Copy)]
enum SingleByte {
    Latin1,
    Windows1252,
    Ascii,
}

impl SingleByte {
    fn of(name: &[u8]) -> Option<Self> {
        if name.eq_ignore_ascii_case(b"ISO-8859-1") || name.eq_ignore_ascii_case(b"latin1") {
            Some(Self::Latin1)
        } else if name.eq_ignore_ascii_case(b"windows-1252") || name.eq_ignore_ascii_case(b"cp1252")
        {
            Some(Self::Windows1252)
        } else if name.eq_ignore_ascii_case(b"US-ASCII") || name.eq_ignore_ascii_case(b"ASCII") {
            Some(Self::Ascii)
        } else {
            None
        }
    }

    fn decode(self, byte: u8) -> char {
        // Windows-1252 differs from Latin-1 only in the C1 range. Keep
        // the exact characters, including both curly double quotes.
        static C1: [char; 32] = [
            '€', '\u{81}', '‚', 'ƒ', '„', '…', '†', '‡', 'ˆ', '‰', 'Š', '‹', 'Œ', '\u{8d}', 'Ž',
            '\u{8f}', '\u{90}', '‘', '’', '“', '”', '•', '–', '—', '˜', '™', 'š', '›', 'œ',
            '\u{9d}', 'ž', 'Ÿ',
        ];
        if matches!(self, Self::Windows1252) && (0x80..0xa0).contains(&byte) {
            C1[usize::from(byte - 0x80)]
        } else {
            char::from(byte)
        }
    }
}

pub(crate) fn unsupported(xml: &[u8]) -> bool {
    declared(xml).is_some_and(|name| !name.eq_ignore_ascii_case(b"UTF-8"))
}

// Test the original bytes for diagnostics and the decoded buffer for tracing.
pub(crate) fn unreadable(xml: &[u8]) -> bool {
    if signed(xml).is_some() {
        return false;
    }
    if let Some(name) = declared(xml)
        && !name.eq_ignore_ascii_case(b"UTF-8")
    {
        return match SingleByte::of(&name) {
            Some(SingleByte::Ascii) => !xml.is_ascii(),
            Some(_) => false,
            None => true,
        };
    }
    utf16(xml).is_none() && std::str::from_utf8(xml).is_err()
}

/// Byte order and length of the optional mark. An XML declaration also
/// identifies the byte order of an unmarked UTF-16LE or UTF-16BE part.
pub(in crate::raw) fn utf16(xml: &[u8]) -> Option<(bool, usize)> {
    match xml {
        [0xff, 0xfe, ..] => Some((true, 2)),
        [0xfe, 0xff, ..] => Some((false, 2)),
        [b'<', 0, b'?', 0, ..] => Some((true, 0)),
        [0, b'<', 0, b'?', ..] => Some((false, 0)),
        _ => None,
    }
}

/// The body after a UTF-8 signature. Like Excel, trust the signature when
/// the bytes agree with it, whatever encoding the declaration names.
fn signed(xml: &[u8]) -> Option<&[u8]> {
    let xml = xml.strip_prefix(b"\xef\xbb\xbf")?;
    std::str::from_utf8(xml).is_ok().then_some(xml)
}

pub(crate) fn utf8(xml: &[u8]) -> Result<Cow<'_, [u8]>> {
    let mut bytes = if let Some((little, mark)) = utf16(xml) {
        crate::raw::reference_scan::decode_utf16(&xml[mark..], little)?.into_bytes()
    } else {
        let Some(name) = declared(xml).filter(|name| !name.eq_ignore_ascii_case(b"UTF-8")) else {
            return Ok(Cow::Borrowed(xml));
        };
        if let Some(body) = signed(xml) {
            body.to_vec()
        } else {
            let Some(page) = SingleByte::of(&name) else {
                return Ok(Cow::Borrowed(xml));
            };
            if matches!(page, SingleByte::Ascii) && !xml.is_ascii() {
                return Ok(Cow::Borrowed(xml));
            }
            // Do not turn a wrong signature into body text.
            let xml = xml.strip_prefix(b"\xef\xbb\xbf").unwrap_or(xml);
            let mut text = String::with_capacity(xml.len());
            text.extend(xml.iter().map(|&b| page.decode(b)));
            text.into_bytes()
        }
    };
    // The buffer can be decoded again: its declaration must name UTF-8.
    if let Some(name) = declared(&bytes).filter(|name| !name.eq_ignore_ascii_case(b"UTF-8"))
        && let Some(key) = memchr::memmem::find(&bytes, b"encoding")
        && let Some(offset) = memchr::memmem::find(&bytes[key + 8..], &name)
    {
        let start = key + 8 + offset;
        bytes.splice(start..start + name.len(), *b"UTF-8");
    }
    Ok(Cow::Owned(bytes))
}

/// A split declaration cannot establish whether UTF-8 offsets are valid.
fn streamable(xml: &[u8]) -> bool {
    if utf16(xml).is_some() {
        return false;
    }
    let xml = xml.strip_prefix(b"\xef\xbb\xbf").unwrap_or(xml);
    if xml.starts_with(b"<?xml") || (!xml.is_empty() && b"<?xml".starts_with(xml)) {
        return memchr::memchr(b'>', xml).is_some() && !unsupported(xml);
    }
    true
}

/// Transcoding needs the whole part. For other encodings return
/// any bytes consumed while looking across short input buffers.
pub(super) fn stream_prefix<'a>(
    input: &mut dyn std::io::BufRead,
    saved: &'a mut [u8; 4],
) -> std::io::Result<Option<&'a [u8]>> {
    let mut used = 0;
    loop {
        let chunk = input.fill_buf()?;
        if used == 0 && chunk.len() >= saved.len() {
            return Ok(streamable(chunk).then_some(&[]));
        }
        if chunk.is_empty() {
            break;
        }
        let take = chunk.len().min(saved.len() - used);
        saved[used..used + take].copy_from_slice(&chunk[..take]);
        input.consume(take);
        used += take;
        if used == saved.len() {
            break;
        }
    }
    Ok(streamable(&saved[..used]).then_some(&saved[..used]))
}
