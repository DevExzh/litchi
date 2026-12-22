//! Shape the physical IWA framing of one archived message.
//!
//! Chart edit tests use these helpers to place a selected message next to a
//! varint width boundary and to write its archive-header length prefix wider
//! than the canonical encoding, as some producers do.

#![allow(
    dead_code,
    reason = "each integration-test crate uses a different subset of these helpers"
)]

use std::io;

use litchi_iwa_archive::{Limits, package::Catalog};
use litchi_iwa_common::wire::{WireView, append_length_delimited_field};
use litchi_iwa_common::{WireLimits, decode_varint_from_bytes, encode_varint_into};
use litchi_iwa_core::{Archive, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::tsp;

type FramingResult<T> = Result<T, Box<dyn std::error::Error>>;

/// An unknown outer field with a three-byte key, used as padding.
pub(crate) const PADDING_FIELD: u32 = 4_778;
const ARCHIVE_INFO_MESSAGE_INFOS_FIELD: u32 = 2;
const MESSAGE_INFO_LENGTH_FIELD: u32 = 3;

/// The varint boundaries of a message length prefix: the largest length
/// that fits one and two bytes.
pub(crate) const VARINT_BOUNDARIES: [usize; 2] = [127, 16_383];

/// Return the number of bytes in the canonical varint encoding of `value`.
pub(crate) fn canonical_width(value: usize) -> usize {
    let mut encoded = Vec::new();
    encode_varint_into(&mut encoded, value as u64);
    encoded.len()
}

/// Return the name of the IWA member holding `identifier`.
pub(crate) fn member_with_object(package: &[u8], identifier: u64) -> FramingResult<String> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    for entry in catalog.iter() {
        if !entry.name().ends_with(".iwa") {
            continue;
        }
        let stream = SnappyStream::decompress(entry.data(), Default::default())?;
        if Archive::parse(stream.as_bytes(), Default::default())?
            .object(identifier)
            .is_some()
        {
            return Ok(entry.name().to_owned());
        }
    }
    Err(io::Error::other("no member holds the object").into())
}

/// Return the identifier of the single object holding a message of `type_`.
pub(crate) fn unique_object_with_message(package: &[u8], type_: u32) -> FramingResult<u64> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let mut found = Vec::new();
    for entry in catalog.iter() {
        if !entry.name().ends_with(".iwa") {
            continue;
        }
        let stream = SnappyStream::decompress(entry.data(), Default::default())?;
        for object in Archive::parse(stream.as_bytes(), Default::default())?.objects {
            if object.messages.iter().any(|message| message.type_ == type_) {
                found.push(
                    object
                        .archive_info
                        .identifier
                        .ok_or_else(|| io::Error::other("object without identifier"))?,
                );
            }
        }
    }
    match found.as_slice() {
        [identifier] => Ok(*identifier),
        _ => Err(io::Error::other("message type is not unique").into()),
    }
}

fn member_stream(package: &[u8], member: &str) -> FramingResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == member)
        .ok_or_else(|| io::Error::other("missing member"))?;
    Ok(SnappyStream::decompress(entry.data(), Default::default())?.into_bytes())
}

fn replace_member_stream(package: &[u8], member: &str, stream: &[u8]) -> FramingResult<Vec<u8>> {
    let compressed = SnappyStream::compress(stream, Default::default())?;
    Ok(
        Catalog::from_bytes(package, Default::default())?.reassemble_to_bytes(
            &[litchi_iwa_archive::package::EntryEdit::new(
                member,
                &compressed,
            )],
            Limits::default(),
        )?,
    )
}

/// Return the selected message's bytes.
pub(crate) fn message_bytes(
    package: &[u8],
    member: &str,
    identifier: u64,
    type_: u32,
) -> FramingResult<Vec<u8>> {
    Archive::parse(&member_stream(package, member)?, Default::default())?
        .object(identifier)
        .and_then(|object| {
            object
                .messages
                .iter()
                .find(|message| message.type_ == type_)
        })
        .map(|message| message.data.clone())
        .ok_or_else(|| io::Error::other("missing message").into())
}

/// Return the package with the selected message padded by an unknown field
/// to exactly `length` bytes. A padded archive is written canonically.
pub(crate) fn with_message_length(
    package: &[u8],
    member: &str,
    identifier: u64,
    type_: u32,
    length: usize,
) -> FramingResult<Vec<u8>> {
    let mut archive = Archive::parse(&member_stream(package, member)?, Default::default())?;
    let message = archive
        .object_mut(identifier)
        .and_then(|object| {
            object
                .messages
                .iter_mut()
                .find(|message| message.type_ == type_)
        })
        .ok_or_else(|| io::Error::other("missing message"))?;
    let base = message.data.len();
    if base == length {
        return Ok(package.to_vec());
    }
    // Key (three bytes) plus a length prefix plus the padding itself.
    let padding = (0..length)
        .find(|padding| base + 3 + canonical_width(*padding) + padding == length)
        .ok_or_else(|| io::Error::other("message cannot be padded to that length"))?;
    append_length_delimited_field(
        &mut message.data,
        PADDING_FIELD,
        &incompressible(padding),
        WireLimits::DEFAULT,
    )?;
    assert_eq!(message.data.len(), length);
    replace_member_stream(package, member, &archive.to_bytes(Default::default())?)
}

/// Return the selected message length and the width of its length prefix in
/// the object's archive header.
pub(crate) fn message_length_framing(
    package: &[u8],
    member: &str,
    identifier: u64,
    type_: u32,
) -> FramingResult<(usize, usize)> {
    let stream = member_stream(package, member)?;
    let mut position = 0;
    while position < stream.len() {
        let (header, body, info) = next_object(&stream, &mut position)?;
        if info.identifier != Some(identifier) {
            continue;
        }
        let _ = body;
        let index = message_index(&info, type_)?;
        let message_info = WireView::parse(&stream[header.clone()], WireLimits::DEFAULT)?
            .fields()
            .filter(|field| field.number() == ARCHIVE_INFO_MESSAGE_INFOS_FIELD)
            .nth(index)
            .ok_or_else(|| io::Error::other("missing message info"))?
            .payload()
            .to_vec();
        let length = WireView::parse(&message_info, WireLimits::DEFAULT)?
            .fields()
            .find(|field| field.number() == MESSAGE_INFO_LENGTH_FIELD)
            .ok_or_else(|| io::Error::other("missing message length"))?
            .raw()
            .len()
            - 1;
        return Ok((info.message_infos[index].length as usize, length));
    }
    Err(io::Error::other("missing object").into())
}

/// Return the package with the selected message's length prefix in the
/// object's archive header written `width` bytes wide.
pub(crate) fn with_message_length_width(
    package: &[u8],
    member: &str,
    identifier: u64,
    type_: u32,
    width: usize,
) -> FramingResult<Vec<u8>> {
    let stream = member_stream(package, member)?;
    let mut output = Vec::with_capacity(stream.len() + width);
    let mut position = 0;
    let mut rewritten = false;
    while position < stream.len() {
        let start = position;
        let (header, body, info) = next_object(&stream, &mut position)?;
        if info.identifier != Some(identifier) {
            output.extend_from_slice(&stream[start..position]);
            continue;
        }
        let index = message_index(&info, type_)?;
        let mut new_header = Vec::with_capacity(header.len() + width);
        let mut info_index = 0;
        for field in WireView::parse(&stream[header], WireLimits::DEFAULT)?.fields() {
            if field.number() != ARCHIVE_INFO_MESSAGE_INFOS_FIELD {
                new_header.extend_from_slice(field.raw());
                continue;
            }
            if info_index == index {
                let mut message_info = Vec::new();
                for inner in WireView::parse(field.payload(), WireLimits::DEFAULT)?.fields() {
                    if inner.number() == MESSAGE_INFO_LENGTH_FIELD {
                        message_info.push((MESSAGE_INFO_LENGTH_FIELD << 3) as u8);
                        push_varint_width(
                            u64::from(info.message_infos[index].length),
                            width,
                            &mut message_info,
                        );
                    } else {
                        message_info.extend_from_slice(inner.raw());
                    }
                }
                append_length_delimited_field(
                    &mut new_header,
                    ARCHIVE_INFO_MESSAGE_INFOS_FIELD,
                    &message_info,
                    WireLimits::DEFAULT,
                )?;
            } else {
                new_header.extend_from_slice(field.raw());
            }
            info_index += 1;
        }
        encode_varint_into(&mut output, new_header.len() as u64);
        output.extend_from_slice(&new_header);
        output.extend_from_slice(&stream[body]);
        rewritten = true;
    }
    if !rewritten {
        return Err(io::Error::other("missing object").into());
    }
    let widened = replace_member_stream(package, member, &output)?;
    assert_eq!(
        message_length_framing(&widened, member, identifier, type_)?.1,
        width
    );
    Ok(widened)
}

fn next_object(
    stream: &[u8],
    position: &mut usize,
) -> FramingResult<(
    std::ops::Range<usize>,
    std::ops::Range<usize>,
    tsp::ArchiveInfo,
)> {
    let (header_length, prefix) = decode_varint_from_bytes(&stream[*position..])
        .map_err(|_| io::Error::other("bad header length"))?;
    let header = *position + prefix..*position + prefix + header_length as usize;
    let info = tsp::ArchiveInfo::decode_from_slice(&stream[header.clone()])?;
    let body_length: usize = info
        .message_infos
        .iter()
        .map(|message| message.length as usize)
        .sum();
    let body = header.end..header.end + body_length;
    *position = body.end;
    Ok((header, body, info))
}

/// Return `length` pseudo-random bytes. Transaction budgets scale with the
/// compressed source size, so padding must not compress away.
fn incompressible(length: usize) -> Vec<u8> {
    let mut state = 0x9e37_79b9_7f4a_7c15_u64;
    (0..length)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state as u8
        })
        .collect()
}

fn message_index(info: &tsp::ArchiveInfo, type_: u32) -> FramingResult<usize> {
    info.message_infos
        .iter()
        .position(|message| message.r#type == type_)
        .ok_or_else(|| io::Error::other("missing message type").into())
}

fn push_varint_width(mut value: u64, width: usize, output: &mut Vec<u8>) {
    assert!((1..=10).contains(&width));
    for index in 0..width {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if index + 1 != width {
            byte |= 0x80;
        }
        output.push(byte);
    }
    assert_eq!(value, 0, "requested varint width is too narrow");
}
