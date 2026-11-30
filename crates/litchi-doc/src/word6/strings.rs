//! Word 6.0/95 string tables, font table and comment descriptors, and their
//! Word 97 forms.
//!
//! Word 6.0/95 store table strings as 8-bit Pascal strings in the
//! `chseTables` character set: an `STTBF` is a two-byte total byte count
//! followed by length-prefixed strings, an `FFN` carries an 8-bit name, an
//! `ATRD` carries 8-bit initials, and the comment owners are a run of
//! Pascal strings. Word 97 stores the same values as UTF-16
//! ([MS-DOC] 2.2.4 `STTB`, 2.9.82 `FFN`, 2.9.7 `ATRDPre10`, 2.9.110
//! `GrpXstAtnOwners`).

use super::Defect;
use super::lower::Report;
use super::text::{Charset, Decoder};

/// Decode 8-bit table text.
pub(super) fn decode(bytes: &[u8], charset: Charset, decoder: &mut Decoder) -> Vec<u16> {
    let table = decoder.table(charset);
    bytes.iter().map(|&byte| table[usize::from(byte)]).collect()
}

/// The strings of a Word 6 `STTBF`, each followed by `extra` opaque bytes.
pub(super) fn sttbf(data: &[u8], extra: usize) -> Option<Vec<(Vec<u8>, Vec<u8>)>> {
    let total = usize::from(u16::from_le_bytes([*data.first()?, *data.get(1)?]));
    let end = total.min(data.len());
    let mut offset = 2usize;
    let mut strings = Vec::new();
    while offset < end {
        let len = usize::from(data[offset]);
        let text = data.get(offset + 1..offset + 1 + len)?.to_vec();
        let tail = offset + 1 + len;
        let bytes = data.get(tail..tail + extra)?.to_vec();
        strings.push((text, bytes));
        offset = tail + extra;
    }
    Some(strings)
}

/// An extended (UTF-16) [MS-DOC] 2.2.4 `STTB` holding `strings`, each
/// followed by its `extra` bytes.
pub(super) fn sttb(strings: &[(Vec<u16>, Vec<u8>)], extra: usize) -> Vec<u8> {
    let mut out = Vec::new();
    out.extend_from_slice(&0xFFFFu16.to_le_bytes());
    out.extend_from_slice(
        &u16::try_from(strings.len())
            .unwrap_or(u16::MAX)
            .to_le_bytes(),
    );
    out.extend_from_slice(&u16::try_from(extra).unwrap_or(0).to_le_bytes());
    for (text, bytes) in strings {
        out.extend_from_slice(&u16::try_from(text.len()).unwrap_or(u16::MAX).to_le_bytes());
        for unit in text {
            out.extend_from_slice(&unit.to_le_bytes());
        }
        out.extend_from_slice(bytes);
    }
    out
}

/// One Word 6 font.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Font {
    /// The `prq`/`fTrueType`/`ff` byte.
    pub(super) family: u8,
    pub(super) weight: [u8; 2],
    /// The Windows character set (`chs`).
    pub(super) charset: u8,
    pub(super) name: Vec<u8>,
    pub(super) alternate: Option<Vec<u8>>,
}

/// The fonts of a Word 6 `SttbfFfn`: a two-byte total length followed by
/// `FFN` records, each a length byte (`cbFfnM1`) and that many bytes.
pub(super) fn fonts(data: &[u8], location: u32, report: &mut Report) -> Vec<Font> {
    let mut fonts = Vec::new();
    let Some(total) = data
        .get(..2)
        .map(|bytes| usize::from(u16::from_le_bytes([bytes[0], bytes[1]])))
    else {
        return fonts;
    };
    let end = total.min(data.len());
    let mut offset = 2usize;
    while offset < end {
        let len = usize::from(data[offset]);
        let Some(record) = data
            .get(offset + 1..offset + 1 + len)
            .filter(|record| record.len() >= 5)
        else {
            report.record(Defect::Table, location);
            break;
        };
        let names = &record[5..];
        let name_end = names
            .iter()
            .position(|&byte| byte == 0)
            .unwrap_or(names.len());
        let alternate_at = usize::from(record[4]);
        let alternate = (alternate_at != 0 && alternate_at < names.len()).then(|| {
            let tail = &names[alternate_at..];
            tail[..tail
                .iter()
                .position(|&byte| byte == 0)
                .unwrap_or(tail.len())]
                .to_vec()
        });
        fonts.push(Font {
            family: record[0],
            weight: [record[1], record[2]],
            charset: record[3],
            name: names[..name_end].to_vec(),
            alternate,
        });
        offset += 1 + len;
    }
    fonts
}

/// The fixed part of a Word 97 `FFN`: `ffid`, `wWeight`, `chs`,
/// `ixchSzAlt`, `panose` and `fs`.
const FFN_FIXED: usize = 39;

/// A Word 97 [MS-DOC] 2.9.85 `SttbfFfn` holding the decoded fonts. A name
/// that does not fit the one-byte record length is shortened.
pub(super) fn font_table(
    fonts: &[(Font, Vec<u16>, Option<Vec<u16>>)],
    report: &mut Report,
    location: u32,
) -> Vec<u8> {
    let mut out = Vec::new();
    out.extend_from_slice(&u16::try_from(fonts.len()).unwrap_or(u16::MAX).to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes());
    for (font, name, alternate) in fonts {
        let room = (255 - FFN_FIXED) / 2;
        let mut name = name.clone();
        let mut alternate = alternate.clone();
        let needed = name.len() + 1 + alternate.as_ref().map_or(0, |alt| alt.len() + 1);
        if needed > room {
            report.record(Defect::Table, location);
            alternate = None;
            name.truncate(room - 1);
        }
        let mut body = Vec::with_capacity(FFN_FIXED + 2 * (name.len() + 2));
        body.push(font.family);
        body.extend_from_slice(&font.weight);
        body.push(font.charset);
        body.push(
            alternate
                .as_ref()
                .map_or(0, |_| u8::try_from(name.len() + 1).unwrap_or(0)),
        );
        body.extend_from_slice(&[0; 34]);
        for unit in name.iter().copied().chain([0]) {
            body.extend_from_slice(&unit.to_le_bytes());
        }
        if let Some(alternate) = &alternate {
            for unit in alternate.iter().copied().chain([0]) {
                body.extend_from_slice(&unit.to_le_bytes());
            }
        }
        out.push(u8::try_from(body.len()).unwrap_or(u8::MAX));
        out.extend_from_slice(&body);
    }
    out
}

/// Pascal strings packed back to back, as Word 6 stores comment owners.
pub(super) fn pascal_strings(data: &[u8]) -> Vec<Vec<u8>> {
    let mut strings = Vec::new();
    let mut offset = 0usize;
    while offset < data.len() {
        let len = usize::from(data[offset]);
        let Some(text) = data.get(offset + 1..offset + 1 + len) else {
            break;
        };
        strings.push(text.to_vec());
        offset += 1 + len;
    }
    strings
}

/// Word 6 `ATRD` size: 10-byte initials, `ibst`, `ak`, `grfbmc`, `lTagBkmk`.
pub(super) const WORD6_ATRD: usize = 20;

/// A Word 97 `ATRDPre10` for Word 6 `ATRD` bytes, with the initials decoded.
/// The comment's range tag is not carried.
pub(super) fn comment_descriptor(atrd: &[u8], charset: Charset, decoder: &mut Decoder) -> [u8; 30] {
    let mut out = [0u8; 30];
    let len = usize::from(atrd[0]).min(9);
    let initials = decode(&atrd[1..1 + len], charset, decoder);
    out[..2].copy_from_slice(&u16::try_from(initials.len()).unwrap_or(0).to_le_bytes());
    for (index, unit) in initials.iter().enumerate() {
        out[2 + index * 2..4 + index * 2].copy_from_slice(&unit.to_le_bytes());
    }
    out[20..22].copy_from_slice(&atrd[10..12]);
    out[26..30].copy_from_slice(&(-1i32).to_le_bytes());
    out
}
