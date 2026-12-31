//! Byte-level `[MS-PPT]` record helpers shared by the element editors.
//!
//! Element edits rewrite one record path of an exact persisted record and
//! copy every other record byte for byte. These helpers frame records
//! without decoding unrelated payloads.

pub(crate) use crate::text_edit::{
    children, drawing_payload as payload, rebuild, record_instance, record_type, record_version,
    shape_id_of,
};

use crate::package::{Error, Result};

/// The eight-byte `RecordHeader` length.
pub(crate) const HEADER_LEN: usize = 8;

/// Encode one record: `version` (4 bits), `instance` (12 bits), type and
/// payload.
pub(crate) fn encode(
    record_type: u16,
    version: u16,
    instance: u16,
    payload: &[u8],
) -> Result<Vec<u8>> {
    let length = u32::try_from(payload.len())
        .map_err(|_error| Error::ResourceLimit("PPT record exceeds u32".into()))?;
    let mut bytes = Vec::with_capacity(HEADER_LEN.saturating_add(payload.len()));
    bytes.extend_from_slice(&((version & 0x0F) | (instance << 4)).to_le_bytes());
    bytes.extend_from_slice(&record_type.to_le_bytes());
    bytes.extend_from_slice(&length.to_le_bytes());
    bytes.extend_from_slice(payload);
    Ok(bytes)
}

/// Encode one container (version `0xF`) from its encoded children.
pub(crate) fn container(record_type: u16, instance: u16, children: &[Vec<u8>]) -> Result<Vec<u8>> {
    encode(record_type, 0x0F, instance, &children.concat())
}

/// UTF-16LE code units of `text`, without a terminator.
pub(crate) fn utf16(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// Collect the direct child records of `record`.
pub(crate) fn child_list(record: &[u8]) -> Result<Vec<&[u8]>> {
    children(record)?.collect()
}

/// Collect the records of a raw record sequence (a payload that is not
/// itself framed as a container, such as `BinaryTagData`).
pub(crate) fn sequence(bytes: &[u8]) -> Result<Vec<&[u8]>> {
    let mut records = Vec::new();
    let mut offset = 0;
    while offset < bytes.len() {
        let tail = &bytes[offset..];
        let length = payload(tail)?.len().saturating_add(HEADER_LEN);
        records.push(&tail[..length]);
        offset += length;
    }
    Ok(records)
}

/// Office discards the alternate DrawingML representation on edit
/// ([MS-ODRAW] 2.3.4.41). A table's copy belongs to its group header,
/// so a changed cell invalidates both its own copy and the table's.
pub(crate) fn finish_drawing_edit(before: &[u8], out: &mut Vec<u8>, start: usize) -> Result<()> {
    let shape = match record_type(before)? {
        0xf004 => start,
        0xf003 => start + HEADER_LEN,
        _ => return Ok(()),
    };
    if before == &out[start..] || out.len() == shape || record_type(&out[shape..])? != 0xf004 {
        return Ok(());
    }
    // PowerPoint takes the table name and frame from the group itself.
    // A header-only edit keeps its independent grid, which may be the
    // only record of a boundary hidden by a merged cell.
    let header = &out[shape..];
    if header.get(10..12) == Some(&0xf009u16.to_le_bytes())
        && (shape == start || payload(&before[HEADER_LEN..])? != payload(header)?)
        && children(header)?.any(|child| {
            child.is_ok_and(|c| {
                record_type(c).ok() == Some(0xf122)
                    && c[HEADER_LEN..].starts_with(&[0x9f, 3, 1, 0, 0, 0, 0xa0])
            })
        })
    {
        return Ok(());
    }
    let old = out.len();
    drop_metro_blob(out, shape)?;
    if shape != start && old != out.len() {
        let len = (out.len() - start - HEADER_LEN) as u32;
        out[start + 4..start + 8].copy_from_slice(&len.to_le_bytes());
    }
    Ok(())
}

const METRO: u16 = 0x03a9;

fn metro_index(data: &[u8], count: u16) -> Option<usize> {
    data.chunks_exact(6)
        .take(usize::from(count))
        .position(|h| u16::from_le_bytes([h[0], h[1]]) & 0x3fff == METRO)
}

/// PowerPoint can put the alternate DrawingML copy in any of the three
/// property tables. Check their descriptors without copying the drawing.
pub(crate) fn has_metro_blob(shape: &crate::odraw::Shape<'_>) -> Result<bool> {
    for field in shape.meta().children() {
        let field = field?;
        if matches!(field.raw_kind(), 0xf00b | 0xf121 | 0xf122)
            && metro_index(field.data(), field.instance()).is_some()
        {
            return Ok(true);
        }
    }
    Ok(false)
}

pub(crate) fn drop_metro_blob(out: &mut Vec<u8>, shape: usize) -> Result<()> {
    use crate::odraw::{
        Limits, Record,
        prop::{Id, Props},
    };
    let mut at = shape + HEADER_LEN;
    let mut end = at + payload(&out[shape..])?.len();
    while at < end {
        let child = &out[at..end];
        let data = payload(child)?;
        let len = HEADER_LEN + data.len();
        if !matches!(record_type(child)?, 0xf00b | 0xf121 | 0xf122) {
            at += len;
            continue;
        }
        let count = record_instance(child)?;
        let index = metro_index(data, count);
        let Some(index) = index else {
            at += len;
            continue;
        };
        // Use the property decoder for complex offsets. Some array lengths
        // exclude the array header, so summing the descriptors is unsafe.
        let limits = Limits::default();
        let (record, _) = Record::parse(child, 0, limits)?;
        let props = Props::parse_with_duplicate_ids(&record, limits)?;
        let blob = props.get_binary(Id::from(METRO)).map(|b| {
            let start = b.as_ptr() as usize - out.as_ptr() as usize;
            start..start + b.len()
        });
        let old = out.len();
        if count == 1 {
            out.drain(at..at + len);
        } else {
            if let Some(range) = blob {
                out.drain(range);
            }
            let field = at + HEADER_LEN + index * 6;
            out.drain(field..field + 6);
            out[at..at + 2].copy_from_slice(&(((count - 1) << 4) | 3).to_le_bytes());
            let size = (len - HEADER_LEN - (old - out.len())) as u32;
            out[at + 4..at + 8].copy_from_slice(&size.to_le_bytes());
        }
        end -= old - out.len();
    }
    let len = (end - shape - HEADER_LEN) as u32;
    out[shape + 4..shape + 8].copy_from_slice(&len.to_le_bytes());
    Ok(())
}
