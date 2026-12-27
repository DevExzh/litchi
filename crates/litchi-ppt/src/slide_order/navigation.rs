//! The slide IDs in named shows and in internal hyperlink locations.
use super::{Result, StructuralChange, Transaction, blank, objects::filter, read_payload_u32};
use crate::{RecordType as T, document_structure, record_wire as wire};
use std::collections::{BTreeMap, BTreeSet, HashSet};

/// Publish show membership with the slide order, including during patch replay.
/// A named show can exist without its optional list of slide IDs.
pub(super) fn publication(
    document: &document_structure::Snapshot,
    inserted: &BTreeMap<u32, Vec<u8>>,
    changes: &[StructuralChange],
) -> Result<Vec<u8>> {
    let bytes = blank::register_inserted_drawings(document.bytes(), inserted)?;
    if !document
        .record()
        .children
        .iter()
        .any(|r| r.record_type == T::NamedShows)
    {
        return Ok(bytes);
    }
    let mut removed = HashSet::new();
    for change in changes {
        if let StructuralChange::Remove(slide) = change {
            removed.insert(read_payload_u32(&slide.payload.group[0].data, 12)?);
        }
    }
    if removed.is_empty() {
        return Ok(bytes);
    }
    let updated = filter(&bytes, &mut |shows| {
        if wire::record_type(shows)? != T::NamedShows.as_u16() {
            return Ok(None);
        }
        filter(shows, &mut |show| {
            if wire::record_type(show)? != T::NamedShow.as_u16() {
                return Ok(None);
            }
            filter(show, &mut |atom| {
                if wire::record_type(atom)? != T::NamedShowSlides.as_u16() {
                    return Ok(None);
                }
                let (ids, tail) = wire::payload(atom)?.as_chunks::<4>();
                let keep = |id: &[u8; 4]| !removed.contains(&u32::from_le_bytes(*id));
                if ids.iter().all(keep) {
                    return Ok(None);
                }
                let mut data = Vec::new();
                for id in ids.iter().filter(|id| keep(id)) {
                    data.extend_from_slice(id);
                }
                data.extend_from_slice(tail);
                Ok(Some(if data.is_empty() {
                    Vec::new()
                } else {
                    wire::rebuild(atom, &data)?
                }))
            })
        })
    })?;
    Ok(updated.unwrap_or(bytes))
}

/// External addresses can have their own slide subaddresses. Only an
/// internal location names a slide in this presentation.
fn location(link: &crate::Record) -> Option<(u32, String)> {
    if link.record_type != T::ExternalHyperlink {
        return None;
    }
    let mut location = None;
    for field in &link.children {
        if field.record_type == T::CString {
            match field.instance {
                1 if !field.data.is_empty() => return None,
                3 => location = Some(field),
                _ => {},
            }
        }
    }
    let id = read_payload_u32(&link.children.first()?.data, 0).ok()?;
    Some((id, crate::text_edit::decode_utf16(&location?.data).ok()?))
}

fn previous_ids(mut history: &[u8], reserve: &mut dyn FnMut(u32)) -> Result<()> {
    // The older records may be incomplete. Only walk framed records, and
    // only inspect slide lists inside earlier documents.
    while let Ok(payload) = wire::payload(history) {
        if wire::record_type(history)? == T::Document.as_u16() {
            for list in wire::children(history)?.map_while(std::result::Result::ok) {
                if wire::record_type(list)? != T::SlideListWithText.as_u16()
                    || wire::record_instance(list)? != 0
                {
                    continue;
                }
                for atom in wire::children(list)?.map_while(std::result::Result::ok) {
                    if wire::record_type(atom)? == T::SlidePersistAtom.as_u16() && atom.len() == 28
                    {
                        reserve(read_payload_u32(atom, 20)?);
                    }
                }
            }
        }
        history = &history[wire::HEADER_LEN + payload.len()..];
    }
    Ok(())
}

impl Transaction {
    /// Reserve dangling references too. In an incremental save, an earlier
    /// DocumentContainer can still name a slide no longer in the live list.
    pub(super) fn available_slide_id(&self, mut first: u32, last: u32) -> Result<u32> {
        let mut reserved = BTreeSet::new();
        let mut reserve = |id| {
            if (first..=0x7fff_ffff).contains(&id) {
                reserved.insert(id);
            }
        };
        let doc = &self.allocation_base.document;
        for slide in doc.slides() {
            reserve(slide.slide_id());
        }
        for r in &doc.record().children {
            if r.record_type == T::ExObjList {
                for (_, link) in r.children.iter().filter_map(location) {
                    if let Ok(id) = link.split(',').next().unwrap_or_default().trim().parse() {
                        reserve(id);
                    }
                }
            }
        }
        if let Ok(Some(named)) =
            crate::NamedShows::parse_with_limits(doc.record(), self.source.limits)
        {
            for show in named.shows {
                for id in show.slide_ids.into_iter().flatten() {
                    reserve(id);
                }
            }
        }
        let view = self.working_presentation()?;
        previous_ids(
            &view.document_stream()[..view.slide_directory().document_offset()],
            &mut reserve,
        )?;
        for id in reserved {
            if id > first.saturating_add(last) {
                break;
            }
            first = id + 1;
        }
        Ok(first)
    }
}
