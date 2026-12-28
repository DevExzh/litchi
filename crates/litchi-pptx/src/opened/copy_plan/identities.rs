//! A duplicated slide keeps drawing IDs and creation IDs, which anchor
//! comments and morph effects. An individual drawing needs a fresh identity.
use super::{Event, Namespace, NsReader, ResolveResult, Result, invalid};
use crate::opened::geometry;
use litchi_core::xml::ReaderOrigin;
use sha2::{Digest, Sha256};

#[derive(Clone, Copy)]
pub(in crate::opened) enum Owner {
    Slide(u32),
    Drawing,
}

pub(in crate::opened) fn present(xml: &[u8]) -> bool {
    memchr::memmem::find(xml, b"creationId").is_some()
        || memchr::memmem::find(xml, b"zmPr").is_some()
}

pub(in crate::opened) fn rewrite(xml: &[u8], seed: u32, owner: Owner) -> Result<Vec<u8>> {
    const P14: &[u8] = b"http://schemas.microsoft.com/office/powerpoint/2010/main";
    const A16: &[u8] = b"http://schemas.microsoft.com/office/drawing/2014/main";
    let mut output = Vec::with_capacity(xml.len());
    let mut creation = None;
    let mut cursor = 0;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    loop {
        let start = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("slide tag offset overflow"))?;
        let event = crate::namespace::reader::identity_event(&mut reader)?;
        let (ns, event) = reader.resolver().resolve_event(event);
        let (Event::Start(tag) | Event::Empty(tag)) = event else {
            if matches!(event, Event::Eof) {
                break;
            }
            continue;
        };
        let ResolveResult::Bound(Namespace(ns)) = ns else {
            continue;
        };
        let local = tag.local_name();
        let key = match (owner, ns, local.as_ref()) {
            (Owner::Slide(_), P14, b"creationId") => b"val".as_slice(),
            (Owner::Drawing, A16, b"creationId") => b"id".as_slice(),
            // A zoom is a new object even if both copies jump to the same destination.
            (_, ns, b"zmPr") if crate::shape::zoom::frame::properties_namespace(ns) => {
                b"id".as_slice()
            },
            _ => continue,
        };
        let Some(value) =
            litchi_ooxml_common::xml::unqualified_attribute_value(&tag, key, reader.decoder())?
        else {
            continue;
        };
        let hash = Sha256::new()
            .chain_update(seed.to_le_bytes())
            .chain_update(start.to_le_bytes())
            .chain_update(value.as_bytes())
            .finalize();
        let updated = if ns == P14 {
            let derived = u32::from_le_bytes(hash[..4].try_into().expect("digest prefix"));
            let next = if value.trim().parse() == Ok(derived) {
                derived.wrapping_add(1)
            } else {
                derived
            };
            creation = Some(next);
            next.to_string()
        } else {
            let id = u128::from_le_bytes(hash[..16].try_into().expect("digest prefix"));
            format!(
                "{{{:08X}-{:04X}-{:04X}-{:04X}-{:012X}}}",
                id >> 96,
                (id >> 80) as u16,
                (id >> 64) as u16,
                (id >> 48) as u16,
                id & 0xffff_ffff_ffff
            )
        };
        let span = geometry::raw_attribute_value_span(&xml[start..], key)?;
        output.extend_from_slice(&xml[cursor..start + span.start]);
        output.extend_from_slice(updated.as_bytes());
        cursor = start + span.end;
    }
    output.extend_from_slice(&xml[cursor..]);
    if let (Owner::Slide(old), Some(creation)) = (owner, creation)
        && memchr::memmem::find(xml, b"sldZmObj").is_some()
    {
        return crate::opened::transaction::zoom::remap_self(output, old, seed, creation);
    }
    Ok(output)
}
