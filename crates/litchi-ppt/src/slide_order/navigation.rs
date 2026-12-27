//! The slide IDs in named shows and in internal hyperlink locations.
use super::{
    Error, Refusal, Result, StructuralChange, Transaction, blank, objects::filter, read_payload_u32,
};
use crate::{RecordType as T, document_structure, record_wire as wire};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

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
    let updated = show_lists(&bytes, &mut |atom| {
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
    })?;
    Ok(updated.unwrap_or(bytes))
}

/// Read the ID lists independently of the names and any future records.
/// When the visitor returns no replacement, the walk allocates nothing.
fn show_lists(
    document: &[u8],
    visit: &mut dyn FnMut(&[u8]) -> Result<Option<Vec<u8>>>,
) -> Result<Option<Vec<u8>>> {
    filter(document, &mut |shows| {
        if wire::record_type(shows)? != T::NamedShows.as_u16() {
            return Ok(None);
        }
        filter(shows, &mut |show| {
            if wire::record_type(show)? != T::NamedShow.as_u16() {
                return Ok(None);
            }
            filter(show, &mut |atom| {
                if wire::record_type(atom)? == T::NamedShowSlides.as_u16() {
                    return visit(atom);
                }
                Ok(None)
            })
        })
    })
}

struct Location {
    link: u32,
    slide: Option<u32>,
    number: Option<usize>,
}

/// Read only the two numeric fields of a local subaddress. An unknown
/// sibling, the title and any data after the terminator stay opaque.
fn location(link: &crate::Record) -> Option<Location> {
    if link.record_type != T::ExternalHyperlink {
        return None;
    }
    let mut id = None;
    let mut address = None;
    for field in &link.children {
        match (field.record_type, field.instance) {
            (T::ExternalHyperlinkAtom, _) => id = read_payload_u32(&field.data, 0).ok(),
            // A nonempty address names another file.
            (T::CString, 1) if !field.data.is_empty() && !field.data.starts_with(&[0, 0]) => {
                return None;
            },
            (T::CString, 3) => address = Some(field.data.as_chunks::<2>().0),
            _ => {},
        }
    }
    let units = address?;
    let end = units
        .iter()
        .position(|u| *u == [0, 0])
        .unwrap_or(units.len());
    let mut fields = units[..end].split(|u| *u == [b',', 0]);
    let mut number = || {
        crate::text_edit::decode_utf16(fields.next()?.as_flattened())
            .ok()?
            .trim()
            .parse::<u32>()
            .ok()
    };
    Some(Location {
        link: id?,
        slide: number(),
        number: number().map(|n| n as usize),
    })
}

fn locations(document: &document_structure::Snapshot) -> impl Iterator<Item = Location> {
    document
        .record()
        .children
        .iter()
        .filter(|r| r.record_type == T::ExObjList)
        .flat_map(|r| &r.children)
        .filter_map(location)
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
        for id in locations(doc).filter_map(|location| location.slide) {
            reserve(id);
        }
        if doc
            .record()
            .children
            .iter()
            .any(|r| r.record_type == T::NamedShows)
        {
            let mut collect = |atom: &[u8]| {
                for id in wire::payload(atom)?.as_chunks::<4>().0 {
                    reserve(u32::from_le_bytes(*id));
                }
                Ok(None)
            };
            show_lists(doc.bytes(), &mut collect)?;
            // Old show lists can survive in the incremental save history.
            // Only traverse framed records. An incomplete older document
            // is not a reason to refuse an edit of the live document.
            let view = self.working_presentation()?;
            let mut history = &view.document_stream()[..view.slide_directory().document_offset()];
            while let Ok(payload) = wire::payload(history) {
                if wire::record_type(history)? == T::Document.as_u16() {
                    let _ = show_lists(history, &mut collect);
                }
                history = &history[wire::HEADER_LEN + payload.len()..];
            }
        }
        for id in reserved {
            if id > first.saturating_add(last) {
                break;
            }
            first = id + 1;
        }
        Ok(first)
    }

    /// Return the link definitions whose targets leave the presentation.
    /// The object scan determines whether any surviving action uses one.
    pub(super) fn update_navigation(&self, cleanup: &mut Option<Vec<u8>>) -> Result<HashSet<u32>> {
        let mut gone = HashSet::new();
        if self
            .structural
            .iter()
            .all(|c| matches!(c, StructuralChange::Document(..)))
        {
            return Ok(gone);
        }
        let doc = &self.working.document;
        let removing = self
            .structural
            .iter()
            .any(|c| matches!(c, StructuralChange::Remove(_)));
        if removing
            && crate::SlideShowSettings::parse(doc.record())
                .ok()
                .flatten()
                .is_some_and(|show| show.flags.use_slide_range)
        {
            return Err(Error::Refused(Refusal::SharedSlideOwner));
        }
        let mut replacements = HashMap::new();
        let mut links = locations(doc).peekable();
        if links.peek().is_none() {
            return Ok(gone);
        }
        let mut order = HashMap::new();
        for (index, slide) in self.document.slides()?.iter().enumerate() {
            order.insert(slide.slide_id(), index + 1);
        }
        let original: HashSet<_> = doc.slides().iter().map(|s| s.slide_id()).collect();
        for Location {
            link: id,
            slide: target,
            number,
        } in links
        {
            // PowerPoint leaves the ordinal unchanged for ID-based links.
            if target.is_some_and(|key| order.contains_key(&key)) {
                continue;
            }
            if target.is_some_and(|key| original.contains(&key)) {
                gone.insert(id);
                continue;
            }
            if target != Some(1) {
                continue;
            }
            // Some writers put 1 in place of the slide ID. Bind the
            // original ordinal before another slide can occupy its slot.
            let Some(old) = number
                .and_then(|n| n.checked_sub(1))
                .and_then(|n| doc.slides().get(n))
            else {
                continue;
            };
            let target = old.slide_id();
            match order.get(&target) {
                None => {
                    gone.insert(id);
                },
                Some(&new) if Some(new) != number => {
                    replacements.insert(id, (target, new));
                },
                _ => {},
            }
        }
        if !replacements.is_empty()
            && let Some(updated) =
                rewrite_ordinals(cleanup.as_deref().unwrap_or(doc.bytes()), &replacements)?
        {
            *cleanup = Some(updated);
        }
        Ok(gone)
    }
}

fn rewrite_ordinals(
    document: &[u8],
    replacements: &HashMap<u32, (u32, usize)>,
) -> Result<Option<Vec<u8>>> {
    filter(document, &mut |list| {
        if wire::record_type(list)? != T::ExObjList.as_u16() {
            return Ok(None);
        }
        filter(list, &mut |link| {
            if wire::record_type(link)? != T::ExternalHyperlink.as_u16() {
                return Ok(None);
            }
            let Some((slide, number)) =
                super::objects::definition(link).and_then(|(id, _, _)| replacements.get(&id))
            else {
                return Ok(None);
            };
            filter(link, &mut |field| {
                if wire::record_type(field)? != T::CString.as_u16()
                    || wire::record_instance(field)? != 3
                {
                    return Ok(None);
                }
                // Keep the title, terminator and any ignored suffix verbatim.
                let bytes = wire::payload(field)?;
                let mut data = wire::utf16(&format!("{slide},{number}"));
                let mut comma = false;
                for (i, unit) in bytes.as_chunks::<2>().0.iter().enumerate() {
                    if *unit == [0, 0] || (comma && *unit == [b',', 0]) {
                        data.extend_from_slice(&bytes[2 * i..]);
                        break;
                    }
                    comma |= *unit == [b',', 0];
                }
                Ok(Some(wire::rebuild(field, &data)?))
            })
        })
    })
}
