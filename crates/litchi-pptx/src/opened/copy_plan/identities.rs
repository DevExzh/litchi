//! Renew PowerPoint's creation identifiers and the local drawing IDs and
//! references of a whole slide without serializing unrelated markup.
use super::{Event, Namespace, NsReader, ResolveResult, Result, invalid};
use crate::opened::{geometry, transaction};
use litchi_core::xml::ReaderOrigin;
use sha2::{Digest, Sha256};
use std::collections::HashMap;

pub(in crate::opened) fn refresh(xml: &[u8], seed: u32) -> Result<Vec<u8>> {
    // Keep IDs small even for long chains of copies. Assign in document order.
    let mut ids = HashMap::new();
    let mut references = Vec::new();
    transaction::visit_shape_ids(
        xml,
        |id| {
            ids.insert(id, 0);
        },
        |id| references.push(id),
    )?;
    for id in references {
        ids.entry(id).or_insert(id);
    }
    rewrite(xml, seed, Some(ids))
}

pub(in crate::opened) fn rewrite(
    xml: &[u8],
    seed: u32,
    mut ids: Option<HashMap<u32, u32>>,
) -> Result<Vec<u8>> {
    const P14: &[u8] = b"http://schemas.microsoft.com/office/powerpoint/2010/main";
    const A16: &[u8] = b"http://schemas.microsoft.com/office/drawing/2014/main";
    let mut output = Vec::with_capacity(xml.len());
    let mut cursor = 0;
    let mut next = seed;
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
        let key = match (ns, local.as_ref()) {
            (P14, b"creationId") => b"val".as_slice(),
            (A16, b"creationId") => b"id".as_slice(),
            (super::PML | super::STRICT_PML, b"subSp") if ids.is_some() => b"spid",
            _ if ids.is_some() => match transaction::shape_id_attribute(ns, local.as_ref()) {
                Some(key) => key,
                None => continue,
            },
            _ => continue,
        };
        let Some(value) =
            litchi_ooxml_common::xml::unqualified_attribute_value(&tag, key, reader.decoder())?
        else {
            continue;
        };
        let updated = if local.as_ref() == b"creationId" {
            let hash = Sha256::new()
                .chain_update(seed.to_le_bytes())
                .chain_update(start.to_le_bytes())
                .chain_update(value.as_bytes())
                .finalize();
            if ns == P14 {
                let derived = u32::from_le_bytes(hash[..4].try_into().expect("digest prefix"));
                if value.trim().parse() == Ok(derived) {
                    derived.wrapping_add(1)
                } else {
                    derived
                }
                .to_string()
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
            }
        } else {
            let Ok(id) = value.trim().parse::<u32>() else {
                continue;
            };
            let Some(map) = &mut ids else { continue };
            // Preserve dangling references without letting them bind to a copy.
            let Some(&mapped) = map.get(&id) else {
                continue;
            };
            if mapped == 0 {
                while map.contains_key(&next) {
                    next += 1;
                }
                map.insert(id, next);
                next += 1;
            }
            map[&id].to_string()
        };
        let span = geometry::raw_attribute_value_span(&xml[start..], key)?;
        output.extend_from_slice(&xml[cursor..start + span.start]);
        output.extend_from_slice(updated.as_bytes());
        cursor = start + span.end;
    }
    output.extend_from_slice(&xml[cursor..]);
    Ok(output)
}
