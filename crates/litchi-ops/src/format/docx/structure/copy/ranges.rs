//! Range numbers are unique within one part only. A block that enters
//! another part takes free numbers where that part uses the same ones:
//! Word pairs the markers by number, so a shared one moves both ranges.
use super::super::transfer;
use super::{Result, refusal};
use litchi_docx::document::Snapshot;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{events::Event, reader::NsReader};
use std::ops::Range;

type Marker<'a> = ((&'static str, &'a [u8]), Range<usize>);

#[inline(never)]
fn markers(xml: &[u8]) -> Result<Vec<Marker<'_>>> {
    let mut found = Vec::new();
    if memchr::memmem::find(xml, b"Start").is_none() {
        return Ok(found);
    }
    let mut reader = NsReader::from_reader(xml);
    loop {
        let tag = match transfer::event(&mut reader)? {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::Eof => return Ok(found),
            _ => continue,
        };
        let Some((family @ ("bookmark" | "perm"), _)) =
            Snapshot::range_marker(tag.local_name().as_ref())
        else {
            continue;
        };
        let mut attrs = tag.checked_attributes();
        while let Some(attr) = transfer::attribute(&mut attrs)? {
            if attr.key.local_name().as_ref() != b"id" {
                continue;
            }
            let start = (attr.value.as_ptr() as usize)
                .checked_sub(xml.as_ptr() as usize)
                .ok_or_else(|| refusal("cannot locate the range number"))?;
            let span = start..start + attr.value.len();
            let id = xml
                .get(span.clone())
                .ok_or_else(|| refusal("cannot locate the range number"))?;
            found.push(((family, id), span));
        }
    }
}

/// Give the ranges of `block` numbers that `part` does not use.
#[inline(never)]
pub(super) fn renumber(
    block: Vec<u8>,
    part: &[u8],
    take: &mut dyn FnMut() -> Result<u32>,
) -> Result<Vec<u8>> {
    let own = markers(&block)?;
    if own.is_empty() {
        return Ok(block);
    }
    let used = markers(part)?;
    // A block holds few ranges, so a list is enough.
    let mut fresh = Vec::new();
    let mut result = Vec::with_capacity(block.len());
    let mut from = 0;
    for (key, span) in own {
        if !used.iter().any(|(other, _)| *other == key) {
            continue;
        }
        let at = match fresh.iter().position(|(old, _)| *old == key) {
            Some(at) => at,
            None => {
                fresh.push((key, take()?.to_string()));
                fresh.len() - 1
            },
        };
        result.extend_from_slice(&block[from..span.start]);
        result.extend_from_slice(fresh[at].1.as_bytes());
        from = span.end;
    }
    result.extend_from_slice(&block[from..]);
    Ok(result)
}
