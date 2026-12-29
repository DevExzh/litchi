//! The optional HLINK cache in a Word hyperlink's datafield.

use crate::HyperlinkCode;
use crate::model::provenance::LinkPart;

const HLINK: &[u8] = &[
    0xd0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9, 0x0b,
];
const URL_MONIKER: &[u8] = &[
    0xe0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9, 0x0b,
];

pub(super) fn part(data: &[u8], link: &HyperlinkCode<'_>) -> Option<LinkPart> {
    let data = data.get(1..)?.strip_prefix(HLINK)?;
    // Invalidate an unreadable cache only on an actual target change.
    Some(LinkPart::Cache {
        stale: stale(data, link).unwrap_or(false),
    })
}

fn number(data: &mut &[u8]) -> Option<u32> {
    let (n, rest) = data.split_first_chunk::<4>()?;
    *data = rest;
    Some(u32::from_le_bytes(*n))
}

// String lengths count UTF-16 units, including the terminator. A URL
// moniker instead counts bytes and can include a trailer after the URL.
fn counted<'a>(data: &mut &'a [u8], unit: usize) -> Option<&'a [u8]> {
    let n = (number(data)? as usize).checked_mul(unit)?;
    let (bytes, rest) = data.split_at_checked(n)?;
    *data = rest;
    Some(bytes)
}

fn stale(mut data: &[u8], link: &HyperlinkCode<'_>) -> Option<bool> {
    if number(&mut data)? != 2 {
        return None;
    }
    let flags = number(&mut data)?;
    for bit in [0x10, 0x80] {
        // Display name, target frame.
        if flags & bit != 0 {
            counted(&mut data, 2)?;
        }
    }
    if let Some(url) = link.external_target.as_deref() {
        if flags & 1 == 0 {
            return Some(true);
        }
        let bytes = if flags & 0x100 != 0 {
            counted(&mut data, 2)?
        } else {
            data = data.strip_prefix(URL_MONIKER)?;
            counted(&mut data, 1)?
        };
        let mut rest = bytes.iter();
        if !url
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .all(|c| Some(&c) == rest.next())
        {
            return Some(true);
        }
        // Word adds a slash to a bare host.
        if !rest.as_slice().starts_with(&[0, 0])
            && !(url
                .split_once("://")
                .is_some_and(|(_, host)| !host.contains(['/', '?', '#']))
                && rest.as_slice().starts_with(&[47, 0, 0, 0]))
        {
            return Some(true);
        }
    } else if flags & 1 != 0 {
        return Some(true);
    }
    if let Some(name) = link.bookmark.as_deref() {
        if flags & 8 == 0 {
            return Some(true);
        }
        let location = counted(&mut data, 2)?;
        return Some(
            !name
                .encode_utf16()
                .chain([0])
                .flat_map(u16::to_le_bytes)
                .eq(location.iter().copied()),
        );
    }
    Some(flags & 8 != 0)
}
