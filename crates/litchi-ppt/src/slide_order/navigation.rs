//! The slide IDs in named shows and in internal hyperlink locations.
use super::{
    Error, Position, Refusal, Result, StructuralChange, Transaction, blank, objects::filter,
    read_payload_u32,
};
use crate::{RecordType as T, document_structure, record_wire as wire};
use std::collections::{BTreeMap, HashMap, HashSet};

mod batch;
pub use batch::SlideRemovals;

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
    // A malformed child sequence is opaque up to its enclosing record.
    // A well-framed sibling still participates in the edit.
    let preserve = |error| match error {
        Error::Package(super::PackageError::Corrupted(_)) => Ok(None),
        other => Err(other),
    };
    filter(document, &mut |shows| {
        if wire::record_type(shows)? != T::NamedShows.as_u16() {
            return Ok(None);
        }
        filter(shows, &mut |show| {
            if wire::record_type(show)? != T::NamedShow.as_u16() {
                return Ok(None);
            }
            filter(show, &mut |atom| {
                if wire::record_type(atom)? == T::NamedShowSlides.as_u16()
                    && atom[..2] == [0, 0]
                    && atom.len().is_multiple_of(4)
                {
                    return visit(atom);
                }
                Ok(None)
            })
            .or_else(preserve)
        })
        .or_else(preserve)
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
    let mut number = || fields.next().and_then(numeric_field);
    Some(Location {
        link: id?,
        slide: number(),
        number: number().map(|n| n as usize),
    })
}

fn numeric_field(units: &[[u8; 2]]) -> Option<u32> {
    crate::text_edit::decode_utf16(units.as_flattened())
        .ok()?
        .trim()
        .parse()
        .ok()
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

fn children_of(record: &[u8], kind: T) -> impl Iterator<Item = &[u8]> {
    wire::children(record)
        .into_iter()
        .flatten()
        .map_while(std::result::Result::ok)
        .filter(move |child| wire::record_type(child).ok() == Some(kind.as_u16()))
}

fn referenced_id(link: &[u8]) -> Option<u32> {
    for field in children_of(link, T::CString) {
        match wire::record_instance(field).ok()? {
            1 if field.len() > 8 && !field[8..].starts_with(&[0, 0]) => return None,
            3 => {
                let units = field[8..].as_chunks::<2>().0;
                return numeric_field(units.split(|u| *u == [b',', 0] || *u == [0, 0]).next()?);
            },
            _ => {},
        }
    }
    None
}

impl Transaction {
    /// A detached notes page and an earlier document can still name a
    /// slide. Inspect those references once for the whole insertion.
    pub(super) fn reserved_slide_ids(&self, first: u32) -> Result<HashSet<u32>> {
        let mut reserved = HashSet::new();
        let mut reserve = |id| {
            if (first..=0x7fff_ffff).contains(&id) {
                reserved.insert(id);
            }
        };
        let view = self.working_presentation()?;
        // A damaged old record must not obscure the live document.
        let (past, current) = view
            .document_stream()
            .split_at(view.slide_directory().document_offset());
        for mut stream in [past, current] {
            while let Ok(payload) = wire::payload(stream) {
                let (record, rest) = stream.split_at(wire::HEADER_LEN + payload.len());
                stream = rest;
                match T::from(wire::record_type(record)?) {
                    T::Document => {
                        let _ = show_lists(record, &mut |atom| {
                            for id in wire::payload(atom)?.as_chunks::<4>().0 {
                                reserve(u32::from_le_bytes(*id));
                            }
                            Ok(None)
                        });
                        for list in children_of(record, T::ExObjList) {
                            for link in children_of(list, T::ExternalHyperlink) {
                                if let Some(id) = referenced_id(link) {
                                    reserve(id);
                                }
                            }
                        }
                    },
                    T::Notes => {
                        for atom in children_of(record, T::NotesAtom) {
                            if let Ok(id) = read_payload_u32(atom, 8) {
                                reserve(id);
                            }
                        }
                    },
                    _ => {},
                }
            }
        }
        Ok(reserved)
    }

    /// Only locations that could change need a search for live actions.
    pub(super) fn navigation(&self) -> Result<Navigation> {
        let mut plan = Navigation::default();
        if self
            .structural
            .iter()
            .all(|c| matches!(c, StructuralChange::Document(..)))
        {
            return Ok(plan);
        }
        let doc = &self.working.document;
        let removing = self
            .structural
            .iter()
            .any(|c| matches!(c, StructuralChange::Remove(_)));
        if removing
            && let Ok(Some(show)) = crate::SlideShowSettings::parse(doc.record())
            && let Some(range) = show.selected_slide_range()
        {
            let mut selected = doc
                .slides()
                .iter()
                .enumerate()
                .take(usize::from(*range.end()))
                .skip(usize::from(*range.start()).saturating_sub(1));
            let kept: HashSet<_> = self
                .document
                .slides()?
                .iter()
                .map(|slide| slide.slide_id())
                .collect();
            if let Some((index, _)) = selected.find(|(_, slide)| !kept.contains(&slide.slide_id()))
            {
                return Err(Error::Refused(Refusal::SlideRange {
                    destination: Position::new(index),
                    start: *range.start(),
                    end: *range.end(),
                }));
            }
        }

        let mut links = locations(doc).peekable();
        if links.peek().is_none() {
            return Ok(plan);
        }
        let mut order = HashMap::new();
        for (index, slide) in self.document.slides()?.iter().enumerate() {
            order.insert(slide.slide_id(), index + 1);
        }
        let original: HashMap<_, _> = doc
            .slides()
            .iter()
            .enumerate()
            .map(|(i, s)| (s.slide_id(), Position::new(i)))
            .collect();
        let mut excluded = HashSet::new();
        if let Ok(tags) = doc
            .record()
            .versioned_binary_tag_records(9, &self.source.limits)
        {
            for tag in tags
                .iter()
                .filter(|r| r.record_type == T::ExternalHyperlink9)
            {
                if let Ok((id, extension)) =
                    crate::HyperlinkExtension::parse(tag, &self.source.limits)
                    && extension.location_is_named_show
                {
                    excluded.insert(id);
                }
            }
        }
        let mut seen = HashSet::new();
        for Location {
            link: id,
            slide: target,
            number,
        } in links
        {
            if excluded.contains(&id) || !seen.insert(id) {
                plan.links.remove(&id);
                continue;
            }
            // PowerPoint leaves the ordinal unchanged for ID-based links.
            if target.is_some_and(|key| order.contains_key(&key)) {
                continue;
            }
            if let Some(&at) = target.and_then(|key| original.get(&key)) {
                plan.links.insert(id, Change::Removed(at));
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
                    plan.links.insert(id, Change::Removed(original[&target]));
                },
                Some(&new) if Some(new) != number => {
                    plan.links.insert(id, Change::Moved(target, new));
                },
                _ => {},
            }
        }
        Ok(plan)
    }
}

enum Change {
    Removed(Position),
    Moved(u32, usize),
}

#[derive(Default)]
pub(super) struct Navigation {
    links: HashMap<u32, Change>,
    owners: HashMap<u32, u32>,
}

impl Navigation {
    pub(super) fn is_empty(&self) -> bool {
        self.links.is_empty()
    }

    pub(super) fn observe(&mut self, id: u32, data: &[u8], owner: u32) {
        if !self.links.contains_key(&id) {
            return;
        }
        if crate::InteractiveInfoAtom::parse_payload(data).is_ok_and(|atom| {
            atom.action == crate::InteractionAction::Hyperlink
                && atom.link_target == crate::InteractionLinkTarget::SlideNumber
        }) {
            self.owners.entry(id).or_insert(owner);
        } else {
            // A shared definition with conflicting actions is ambiguous.
            self.links.remove(&id);
        }
    }

    pub(super) fn finish(
        self,
        doc: &document_structure::Snapshot,
        cleanup: &mut Option<Vec<u8>>,
    ) -> Result<()> {
        let mut replacements = HashMap::new();
        let mut blocked = None;
        for (id, change) in self.links {
            let Some(&owner) = self.owners.get(&id) else {
                continue;
            };
            match change {
                Change::Removed(target) => {
                    let link = (id, target, owner);
                    if blocked.is_none_or(|prior| link < prior) {
                        blocked = Some(link);
                    }
                },
                Change::Moved(target, new) => {
                    replacements.insert(id, (target, new));
                },
            }
        }
        if let Some((id, destination, owner)) = blocked {
            let source = doc
                .slides()
                .iter()
                .position(|s| s.persist_id() == owner)
                .map(Position::new);
            return Err(Error::Refused(Refusal::SlideLink {
                destination,
                source,
                id,
            }));
        }
        if !replacements.is_empty()
            && let Some(updated) =
                rewrite_ordinals(cleanup.as_deref().unwrap_or(doc.bytes()), &replacements)?
        {
            *cleanup = Some(updated);
        }
        Ok(())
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
