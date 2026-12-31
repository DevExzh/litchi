//! The slide IDs in named shows and in internal hyperlink locations.
use super::{
    Error, Position, Refusal, Result, StructuralChange, Transaction, blank, objects::filter,
    read_payload_u32,
};
use crate::hyperlink::SlideAddress;
use crate::{RecordType as T, document_structure, record_wire as wire};
use std::collections::{BTreeMap, HashMap, HashSet};

mod batch;
mod clicks;
pub(super) mod removal;
pub use batch::SlideRemovals;
use std::sync::Arc;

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
    let updated = show_lists(&bytes, &mut |_, atom| {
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
    visit: &mut dyn FnMut(&[u8], &[u8]) -> Result<Option<Vec<u8>>>,
) -> Result<Option<Vec<u8>>> {
    // A malformed child sequence is opaque up to its enclosing record.
    // A well-framed sibling still participates in the edit.
    let preserve = |error| match error {
        Error::Package(super::PackageError::Corrupted(_)) => Ok(None),
        other => Err(other),
    };
    filter(document, &mut |shows| {
        if wire::record_type(shows)? != T::NamedShows.as_u16() || shows[..2] != [15, 0] {
            return Ok(None);
        }
        filter(shows, &mut |show| {
            if wire::record_type(show)? != T::NamedShow.as_u16() || show[..2] != [15, 0] {
                return Ok(None);
            }
            filter(show, &mut |atom| {
                if wire::record_type(atom)? == T::NamedShowSlides.as_u16()
                    && atom[..2] == [0, 0]
                    && atom.len().is_multiple_of(4)
                {
                    return visit(show, atom);
                }
                Ok(None)
            })
            .or_else(preserve)
        })
        .or_else(preserve)
    })
}

fn numeric_field(units: &[[u8; 2]]) -> Option<u32> {
    crate::text_edit::decode_utf16(units.as_flattened())
        .ok()?
        .trim()
        .parse()
        .ok()
}

/// An unknown variant or damaged subaddress must not be rewritten. Parse
/// definitions individually so an unrelated one cannot hide a valid link.
fn locations<'a>(
    document: &'a document_structure::Snapshot,
    limits: &'a crate::SourceLimits,
) -> impl Iterator<Item = (u32, SlideAddress)> + 'a {
    document
        .record()
        .children
        .iter()
        .filter(|r| r.record_type == T::ExObjList)
        .flat_map(|r| &r.children)
        .filter(|r| {
            r.record_type == T::ExternalHyperlink
                && r.children
                    .iter()
                    .any(|c| c.record_type == T::CString && c.instance == 3)
        })
        .filter_map(|record| {
            let link = crate::Hyperlink::parse(record, limits).ok()?;
            Some((link.id, link.slide_address()?))
        })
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
        if let Some(bindings) = &self.destinations.0 {
            for binding in bindings.values() {
                if let Some((_, slide_id)) = binding.identity {
                    reserve(slide_id);
                }
            }
        }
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
                        let _ = show_lists(record, &mut |_, atom| {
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
                .map(|slide| slide.persist_id())
                .collect();
            if let Some((index, _)) =
                selected.find(|(_, slide)| !kept.contains(&slide.persist_id()))
            {
                return Err(Error::Refused(Refusal::SlideRange {
                    destination: Position::new(index),
                    start: *range.start(),
                    end: *range.end(),
                }));
            }
        }

        let Some(bindings) = &self.destinations.0 else {
            return Ok(plan);
        };
        let order: HashMap<_, _> = self
            .document
            .slides()?
            .iter()
            .enumerate()
            .map(|(i, s)| (s.persist_id(), (s.slide_id(), i)))
            .collect();
        for (&id, binding) in bindings.iter() {
            let at = binding.at;
            let Some((persist, slide)) = binding.identity else {
                if at.get() < order.len() {
                    plan.links.insert(id, Change::Reactivated(at));
                }
                continue;
            };
            let change = match order.get(&persist) {
                Some(&(actual, new)) if actual == slide => {
                    if !binding.ordinal || at.get() == new {
                        continue;
                    }
                    Change::Moved(slide, new + 1)
                },
                _ => Change::Removed(at, binding.ordinal.then_some(slide)),
            };
            plan.links.insert(id, change);
        }
        Ok(plan)
    }
}

/// The original position is for diagnostics and for detecting a changed
/// ordinal. Only the persist object and its slide ID identify a destination.
#[derive(Debug, Clone, Copy)]
struct Binding {
    identity: Option<(u32, u32)>,
    at: Position,
    ordinal: bool,
}

impl Binding {
    fn new(slide: document_structure::Slide, at: Position, ordinal: bool) -> Self {
        Self {
            identity: Some((slide.persist_id(), slide.slide_id())),
            at,
            ordinal,
        }
    }
}

/// Keyed by hyperlink definition, shared with the edit's rollback snapshots.
#[derive(Debug, Clone, Default)]
pub(super) struct Destinations(Option<Arc<HashMap<u32, Binding>>>);

impl Destinations {
    pub(super) fn open(doc: &document_structure::Snapshot, limits: &crate::SourceLimits) -> Self {
        let mut links = locations(doc, limits).peekable();
        if links.peek().is_none() {
            return Self::default();
        }
        let slides = doc.slides();
        let original: HashMap<_, _> = slides
            .iter()
            .enumerate()
            .map(|(i, s)| (s.slide_id(), i))
            .collect();
        let mut bindings = HashMap::new();
        let mut seen = HashSet::new();
        for (id, address) in links {
            if !seen.insert(id) {
                bindings.remove(&id);
                continue;
            }
            let binding = match address.position(slides.len(), &|id| original.get(&id).copied()) {
                Some(at) => Binding::new(
                    slides[at.get()],
                    at,
                    matches!(address, SlideAddress::Ordinal(_)),
                ),
                None => {
                    let SlideAddress::Ordinal(at) = address else {
                        continue;
                    };
                    Binding {
                        identity: None,
                        at: Position::new(at),
                        ordinal: true,
                    }
                },
            };
            bindings.insert(id, binding);
        }
        if !bindings.is_empty()
            && let Ok(tags) = doc.record().versioned_binary_tag_records(9, limits)
        {
            for tag in tags
                .iter()
                .filter(|r| r.record_type == T::ExternalHyperlink9)
            {
                // A named show can itself have a comma-separated numeric name.
                // Unknown flags also leave the interpretation ambiguous.
                if let Some(atom) = tag
                    .children
                    .iter()
                    .find(|c| c.record_type == T::ExternalHyperlinkAtom)
                    && let Ok(id) = read_payload_u32(&atom.data, 0)
                    && bindings.contains_key(&id)
                    && !crate::HyperlinkExtension::parse(tag, limits)
                        .is_ok_and(|(_, extension)| !extension.location_is_named_show)
                {
                    bindings.remove(&id);
                }
            }
        }
        Self(Some(Arc::new(bindings)))
    }
}

enum Change {
    Reactivated(Position),
    Removed(Position, Option<u32>),
    Moved(u32, usize),
}

#[derive(Default)]
pub(super) struct Navigation {
    links: HashMap<u32, Change>,
    owners: HashMap<u32, u32>,
    sites: Vec<(u32, u32, Option<Arc<str>>)>,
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
            if matches!(self.links.get(&id), Some(Change::Removed(..))) {
                self.sites.push((id, owner, None));
            }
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
                Change::Reactivated(target) | Change::Removed(target, _) => {
                    let link = (id, target, owner, matches!(change, Change::Reactivated(_)));
                    if blocked.is_none_or(|prior| link < prior) {
                        blocked = Some(link);
                    }
                },
                Change::Moved(target, new) => {
                    replacements.insert(id, (target, new));
                },
            }
        }
        if let Some((id, destination, owner, reactivated)) = blocked {
            if reactivated {
                return Err(Error::Refused(Refusal::DanglingOrdinal { id, destination }));
            }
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
