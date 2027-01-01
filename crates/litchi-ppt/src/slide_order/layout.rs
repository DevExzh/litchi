//! Layout hints and shape inheritance in live presentation slides.
use super::{Error, PackageError, Position, Refusal, Result, Transaction, records::Replacement};
use crate::record_wire as wire;
use crate::writer::spec::SlideLayoutType as Geometry;
use crate::{PlaceholderAtom, PlaceholderContext, PlaceholderKind as P, RecordType, SourceLimits};

mod binding;
pub(super) mod outline;
mod title;

/// The layout and inheritance fields of a presentation slide's `SlideAtom`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SlideLayout {
    /// Native layout hint. Changing this hint does not move shapes.
    pub geometry: Geometry,
    /// The eight `PlaceholderEnum` hints, including any unused slots.
    pub placeholders: [u8; 8],
    /// Main or title master identifier. Zero means no master.
    pub master_id: u32,
    /// Whether the slide inherits its master's objects.
    pub master_objects: bool,
    /// Whether the slide inherits its master's color scheme.
    pub master_scheme: bool,
    /// Whether the slide inherits its master's background.
    pub master_background: bool,
}

impl SlideLayout {
    fn parse(data: &[u8]) -> Option<Self> {
        let data: &[u8; 24] = data.try_into().ok()?;
        let geometry = match u32::from_le_bytes(data[..4].try_into().ok()?) {
            0 => Geometry::TitleSlide,
            1 => Geometry::TitleBody,
            7 => Geometry::TitleOnly,
            8 => Geometry::TwoColumns,
            9 => Geometry::TwoRows,
            10 => Geometry::ColumnTwoRows,
            11 => Geometry::TwoRowsColumn,
            13 => Geometry::TwoColumnsRow,
            14 => Geometry::FourObjects,
            15 => Geometry::BigObject,
            16 => Geometry::Blank,
            17 => Geometry::VerticalTitleBody,
            18 => Geometry::VerticalTwoRows,
            _ => return None,
        };
        Some(Self {
            geometry,
            placeholders: data[4..12].try_into().ok()?,
            master_id: u32::from_le_bytes(data[12..16].try_into().ok()?),
            master_objects: data[20] & 1 != 0,
            master_scheme: data[20] & 2 != 0,
            master_background: data[20] & 4 != 0,
        })
    }
}

impl crate::Slide<'_> {
    /// The optional SlideNameAtom, independent of the title placeholder.
    #[must_use]
    pub fn name(&self) -> Option<String> {
        let mut names = self
            .record()
            .children
            .iter()
            .filter(|r| r.record_type == RecordType::CString && r.instance == 3);
        let record = names.next()?;
        if names.next().is_some() || record.version != 0 {
            return None;
        }
        crate::master::metadata::Name::from_wire(&record.data)
            .ok()
            .map(|n| n.into_string())
    }

    /// Returns the unique native layout assignment, if present and recognized.
    #[must_use]
    pub fn layout(&self) -> Option<SlideLayout> {
        let mut atoms = self
            .record()
            .children
            .iter()
            .filter(|c| c.record_type == RecordType::SlideAtom);
        let atom = atoms.next()?;
        if atoms.next().is_some() || atom.instance != 0 || atom.version != 2 {
            return None;
        }
        SlideLayout::parse(&atom.data)
    }
}

fn refuse(reason: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "slide layout",
        reason,
    })
}

/// SlideNameAtom is the optional CString immediately after the active scheme
/// ([MS-PPT] 2.5.1 and 2.5.17).
pub(super) fn named_slide(page: &[u8], name: &str) -> Result<Vec<u8>> {
    use crate::master::metadata::Name;
    if name.is_empty()
        || name.contains('\0')
        || name.encode_utf16().count() > crate::master::metadata::MAX_NAME_BYTES / 2
    {
        return Err(Error::Refused(Refusal::InvalidElementValue {
            element: "slide name",
            reason: "use a nonempty name without NUL of at most 8192 UTF-16 units",
        }));
    }
    let mut start = None;
    let mut end = None;
    let mut offset = 8;
    for child in wire::children(page)? {
        let child = child?;
        match wire::record_type(child)? {
            0x07f0
                if wire::record_type(page)? == RecordType::MainMaster.as_u16()
                    && wire::record_instance(child)? == 6 => {},
            0x07f0 => {
                if child.len() != 40
                    || child[..2] != [16, 0]
                    || start.replace(offset + child.len()).is_some()
                {
                    return Err(refuse(
                        "the slide needs a unique color scheme before its name",
                    ));
                }
            },
            t if t == RecordType::CString.as_u16() && wire::record_instance(child)? == 3 => {
                if start != Some(offset) || wire::record_version(child)? != 0 {
                    return Err(refuse("the slide name is misplaced or ambiguous"));
                }
                Name::from_wire(&child[8..])?;
                end = Some(offset + child.len());
            },
            _ => {},
        }
        offset += child.len();
    }
    let at = start.ok_or_else(|| refuse("the slide has no color scheme"))?;
    let mut data = page[8..at].to_vec();
    data.extend(wire::encode(
        RecordType::CString.as_u16(),
        0,
        3,
        &wire::utf16(name),
    )?);
    data.extend_from_slice(&page[end.unwrap_or(at)..]);
    Ok(wire::rebuild(page, &data)?)
}

impl Transaction {
    pub(crate) fn set_slide_name(&mut self, position: Position, name: &str) -> Result<()> {
        self.stage_records(Some(position), false, |view| {
            let page = view.slide.ok_or_else(|| refuse("missing slide"))?.bytes;
            Ok(Replacement {
                slide: Some(named_slide(page, name)?),
                document: None,
            })
        })
        .map(drop)
    }
}

fn incompatible() -> Error {
    refuse("the layout must accommodate all existing positioned placeholders")
}

// [MS-PPT] 2.5.10. Fill empty slots with the default hint for the new
// geometry, preserving the kind and position of each occupied slot.
fn hints(geometry: Geometry, occupied: &[u8; 8]) -> Result<[u8; 8]> {
    use P::{Body, CenterTitle, Graph, Object, SubTitle, Title, VerticalBody, VerticalTitle};
    let defaults: &[P] = match geometry {
        Geometry::TitleSlide => &[CenterTitle, SubTitle],
        Geometry::TitleBody => &[Title, Body],
        Geometry::TitleOnly => &[Title],
        Geometry::TwoColumns => &[Title, Body, Body],
        Geometry::TwoRows => &[Title, Body, Object],
        Geometry::ColumnTwoRows => &[Title, Body, Object, Object],
        Geometry::TwoRowsColumn => &[Title, Object, Object, Body],
        Geometry::TwoColumnsRow => &[Title, Object, Object, Body],
        Geometry::FourObjects => &[Title, Object, Object, Object, Object],
        Geometry::BigObject => &[Object],
        Geometry::Blank => &[],
        Geometry::VerticalTitleBody => &[VerticalTitle, VerticalBody],
        Geometry::VerticalTwoRows => &[VerticalTitle, VerticalBody, Graph],
        Geometry::MasterTitle => return Err(incompatible()),
    };
    let mut result = [0; 8];
    if occupied[defaults.len()..].iter().any(|&slot| slot != 0) {
        return Err(incompatible());
    }
    for (i, &kind) in defaults.iter().enumerate() {
        result[i] = if occupied[i] == 0 {
            kind as u8
        } else {
            occupied[i]
        };
    }
    if !geometry.accepts_slide_placeholders(&result)
        || (geometry == Geometry::TitleSlide && result[0] != CenterTitle as u8)
    {
        return Err(incompatible());
    }
    Ok(result)
}

#[derive(Default)]
struct Placeholders {
    roles: [Option<u32>; 11],
    occupied: [u8; 8],
}

fn ambiguous() -> Error {
    refuse("a master shape or placeholder is missing or ambiguous")
}

impl Placeholders {
    fn insert(
        &mut self,
        id: u32,
        atom: PlaceholderAtom,
        context: PlaceholderContext,
    ) -> Result<()> {
        if atom.position == -1 {
            return Ok(());
        }
        if context == PlaceholderContext::PresentationSlide {
            let pos = usize::try_from(atom.position).map_err(|_| incompatible())?;
            let slot = self.occupied.get_mut(pos).ok_or_else(incompatible)?;
            if *slot != 0 {
                return Err(ambiguous());
            }
            *slot = atom.kind as u8;
        } else {
            let slot = self
                .roles
                .get_mut(atom.kind as usize)
                .ok_or_else(ambiguous)?;
            if slot.replace(id).is_some() {
                return Err(ambiguous());
            }
        }
        Ok(())
    }
}

fn outline_slot(geometry: Geometry, index: usize) -> usize {
    if index == 1 && matches!(geometry, Geometry::TwoRowsColumn | Geometry::TwoColumnsRow) {
        3
    } else {
        index
    }
}

fn master_field(shape: &[u8]) -> Result<Option<(usize, u32)>> {
    scalar_field(shape, 0x0301)
}

/// Locate one scalar across all property tables. Refuse duplicate,
/// complex or picture-backed owners.
fn scalar_field(shape: &[u8], property: u16) -> Result<Option<(usize, u32)>> {
    let mut at = wire::HEADER_LEN;
    let mut field = None;
    for child in wire::children(shape)? {
        let child = child?;
        if matches!(wire::record_type(child)?, 0xf00b | 0xf121 | 0xf122) {
            let count = usize::from(wire::record_instance(child)?);
            let entries = wire::payload(child)?
                .get(..count * 6)
                .ok_or_else(ambiguous)?;
            for (i, entry) in entries.chunks_exact(6).enumerate() {
                let opid = u16::from_le_bytes([entry[0], entry[1]]);
                if opid & 0x3fff == property {
                    if field.is_some() || opid != property {
                        return Err(ambiguous());
                    }
                    field = Some((at + 10 + i * 6, super::read_payload_u32(entry, 2)?));
                }
            }
        }
        at += child.len();
    }
    Ok(field)
}

struct DrawingShape<'a> {
    bytes: &'a [u8],
    offset: usize,
    depth: usize,
    id: u32,
    placeholder: Option<PlaceholderAtom>,
}

/// Walk each shape once, retaining offsets relative to the same persisted
/// record. Only direct client data owns a placeholder.
fn drawing(
    record: &[u8],
    context: PlaceholderContext,
    limits: SourceLimits,
    visit: &mut dyn FnMut(DrawingShape<'_>) -> Result<()>,
) -> Result<Placeholders> {
    let mut result = Placeholders::default();
    let mut stack = Vec::new();
    let mut at = wire::HEADER_LEN;
    for child in wire::children(record)? {
        let child = child?;
        if wire::record_type(child)? == RecordType::PPDrawing.as_u16() {
            stack.push((child, at, 0usize));
        }
        at += child.len();
    }
    if stack.len() != 1 {
        return Err(ambiguous());
    }
    super::records::check_drawing(wire::payload(stack[0].0)?, limits)?;
    let mut ids = std::collections::BTreeSet::new();
    while let Some((container, start, depth)) = stack.pop() {
        if depth > limits.max_depth() {
            return Err(PackageError::ResourceLimit("PPT layout drawing depth".into()).into());
        }
        let mut offset = start + wire::HEADER_LEN;
        for child in wire::children(container)? {
            let child = child?;
            match wire::record_type(child)? {
                0xf002 | 0xf003 => stack.push((child, offset, depth + 1)),
                0xf004 => {
                    let mut id = None;
                    let mut placeholder = None;
                    for item in wire::children(child)? {
                        let item = item?;
                        match wire::record_type(item)? {
                            0xf00a => {
                                let value = super::read_payload_u32(item, 8)?;
                                if item.len() != 16
                                    || value == 0
                                    || id.replace(value).is_some()
                                    || !ids.insert(value)
                                {
                                    return Err(ambiguous());
                                }
                            },
                            0xf011 => {
                                for atom in wire::children(item)? {
                                    let atom = atom?;
                                    if wire::record_type(atom)?
                                        == RecordType::OEPlaceholderAtom.as_u16()
                                    {
                                        if placeholder.is_some() || atom[..2] != [0, 0] {
                                            return Err(ambiguous());
                                        }
                                        placeholder = Some(
                                            PlaceholderAtom::parse_payload(
                                                wire::payload(atom)?,
                                                context,
                                            )
                                            .map_err(|_| ambiguous())?,
                                        );
                                    }
                                }
                            },
                            _ => {},
                        }
                    }
                    let id = id.ok_or_else(ambiguous)?;
                    if let Some(atom) = placeholder {
                        result.insert(id, atom, context)?;
                    }
                    visit(DrawingShape {
                        bytes: child,
                        offset,
                        depth,
                        id,
                        placeholder,
                    })?;
                },
                _ => {},
            }
            offset += child.len();
        }
    }
    Ok(result)
}

pub(super) fn master_record(
    snapshot: &super::Snapshot,
    id: u32,
    title: bool,
) -> Result<(Vec<u8>, PlaceholderContext)> {
    let mut matches = snapshot
        .document
        .masters()
        .iter()
        .filter(|m| m.master_id() == id);
    let owner = matches
        .next()
        .ok_or(Error::Refused(Refusal::MissingMasterDependency {
            master_id: id,
        }))?;
    if matches.next().is_some() || id < 0x8000_0000 {
        return Err(ambiguous());
    }
    let bytes = super::persisted_record(snapshot, owner.persist_id())?;
    let context = match wire::record_type(&bytes)? {
        kind if kind == RecordType::MainMaster.as_u16() => PlaceholderContext::MainMaster,
        kind if kind == RecordType::Slide.as_u16() && title => PlaceholderContext::TitleMaster,
        _ => return Err(refuse("a title master requires a title slide")),
    };
    let atom = super::blank::find_nested(&bytes, &[RecordType::SlideAtom.as_u16()])?
        .ok_or_else(ambiguous)?;
    let expected = if context == PlaceholderContext::TitleMaster {
        2
    } else {
        1
    };
    if atom.len() != 32
        || atom[..2] != [2, 0]
        || bytes.get(8..40) != Some(atom)
        || super::read_payload_u32(atom, 8)? != expected
    {
        return Err(ambiguous());
    }
    Ok((bytes, context))
}

fn master(snapshot: &super::Snapshot, id: u32, title: bool) -> Result<(Placeholders, Vec<u8>)> {
    let (bytes, context) = master_record(snapshot, id, title)?;
    let mut slots = drawing(&bytes, context, snapshot.limits, &mut |shape| {
        if shape.placeholder.is_some() {
            super::order::placeholder(shape.bytes)?;
        }
        Ok(())
    })?;
    // Title masters have a centered title and subtitle in the same two
    // slots occupied by the main master's title and body.
    if context == PlaceholderContext::TitleMaster {
        master_record(snapshot, super::read_payload_u32(&bytes, 28)?, false)?;
        slots
            .roles
            .swap(P::MasterTitle as usize, P::MasterCenterTitle as usize);
        slots
            .roles
            .swap(P::MasterBody as usize, P::MasterSubTitle as usize);
    }
    Ok((slots, bytes))
}

impl Transaction {
    pub(crate) fn set_slide_layout(
        &mut self,
        position: Position,
        geometry: Option<Geometry>,
        master_id: Option<u32>,
    ) -> Result<()> {
        let update_roles = master_id.is_some()
            && matches!(geometry, Some(Geometry::TitleSlide | Geometry::TitleBody));
        let persist = if update_roles {
            self.require_position(position)?;
            self.document.slides()?[position.get()].persist_id()
        } else {
            0
        };
        self.stage_records(Some(position), update_roles, |view| {
            let source = view.slide.ok_or_else(ambiguous)?.bytes;
            let mut atom = None;
            let mut round_trip = false;
            for child in wire::children(source)? {
                let child = child?;
                let ty = wire::record_type(child)?;
                if ty == RecordType::SlideAtom.as_u16() {
                    if atom.is_some() || child[..2] != [2, 0] || source.get(8..40) != Some(child) {
                        return Err(ambiguous());
                    }
                    atom = SlideLayout::parse(wire::payload(child)?);
                    if atom.is_none() {
                        return Err(incompatible());
                    }
                }
                round_trip |= ty == RecordType::RoundTripContentMasterId12Atom.as_u16();
            }
            let old = atom.ok_or_else(ambiguous)?;
            let requested = geometry;
            let override_layout = round_trip && geometry.is_some() && master_id.is_none();
            let geometry = geometry.unwrap_or(old.geometry);
            let id = master_id.unwrap_or(old.master_id);
            if geometry == old.geometry && id == old.master_id {
                return Ok(Replacement {
                    slide: if override_layout {
                        without_binding(source)?
                    } else {
                        None
                    },
                    document: None,
                });
            }
            let mut output = source.to_vec();
            let new_title = geometry == Geometry::TitleSlide;
            let remap = if id == old.master_id {
                if old.geometry == Geometry::TitleSlide && !new_title {
                    master(view.snapshot, id, false)?;
                }
                None
            } else {
                let (before, _) = master(
                    view.snapshot,
                    old.master_id,
                    old.geometry == Geometry::TitleSlide,
                )?;
                let (after, target) = master(view.snapshot, id, new_title)?;
                Some((before, after, target))
            };
            let mut positions = [None; 8];
            let mut roles = binding::Roles::default();
            let slide = drawing(
                source,
                PlaceholderContext::PresentationSlide,
                view.snapshot.limits,
                &mut |shape| {
                    let binding = match &remap {
                        Some(masters) => master_field(shape.bytes)?
                            .filter(|&(_, id)| id != 0)
                            .map(|field| (masters, field)),
                        None => None,
                    };
                    // An unpositioned table header carries a placeholder but
                    // does not claim a slot in either layout.
                    if shape.placeholder.is_some_and(|ph| ph.position >= 0) || binding.is_some() {
                        super::order::placeholder(shape.bytes)?;
                    }
                    if old.geometry != geometry
                        && let Some(ph) = shape.placeholder
                    {
                        let index = if ph.position >= 0 {
                            Some(ph.position as usize)
                        } else {
                            // A detached outline placeholder still owns a
                            // specific text header. Inline text has no slot.
                            super::blank::find_nested(
                                shape.bytes,
                                &[0xf00d, RecordType::OutlineTextRefAtom as u16],
                            )?
                            .map(|r| super::read_payload_u32(r, 8))
                            .transpose()?
                            .map(|n| outline_slot(geometry, n as usize))
                        };
                        if let Some(pos) = index.and_then(|n| positions.get_mut(n)) {
                            let slot = super::blank::find_nested(
                                shape.bytes,
                                &[0xf011, RecordType::OEPlaceholderAtom as u16],
                            )?
                            .ok_or_else(ambiguous)?;
                            let offset = slot.as_ptr() as usize - shape.bytes.as_ptr() as usize;
                            let at = shape.offset + offset + 8;
                            let kind = if remap.is_some() {
                                binding::role(old.geometry, geometry, ph.kind)
                            } else {
                                ph.kind
                            };
                            if kind != ph.kind {
                                roles.change(&shape, &mut output, ph.kind, kind)?;
                                output[at + 4] = kind as u8;
                            }
                            if pos.replace((at, kind as u8)).is_some() {
                                return Err(ambiguous());
                            }
                        }
                    }
                    if let Some(((before, after, _), (pos, reference))) = binding {
                        let role = before
                            .roles
                            .iter()
                            .position(|&value| value == Some(reference))
                            .ok_or_else(ambiguous)?;
                        let new_id = after.roles[role].ok_or_else(ambiguous)?;
                        output[shape.offset + pos..shape.offset + pos + 4]
                            .copy_from_slice(&new_id.to_le_bytes());
                    }
                    Ok(())
                },
            )?;
            if old.geometry != geometry {
                let placeholders =
                    hints(geometry, &slide.occupied).or_else(|_| hints(geometry, &[0; 8]))?;
                for (i, position) in positions.into_iter().enumerate() {
                    if let Some((at, kind)) = position {
                        let index = if placeholders[i] == kind {
                            i as i32
                        } else {
                            -1
                        };
                        output[at..at + 4].copy_from_slice(&index.to_le_bytes());
                    }
                }
                output[16..20].copy_from_slice(&(geometry as u32).to_le_bytes());
                output[20..28].copy_from_slice(&placeholders);
            }
            output[28..32].copy_from_slice(&id.to_le_bytes());
            if let Some((_, _, target)) = remap {
                binding::retarget(&mut output, &target, requested)?;
            } else if round_trip {
                output = without_binding(&output)?.ok_or_else(ambiguous)?;
            }
            Ok(Replacement {
                slide: Some(output),
                document: roles.apply(view.document, persist)?,
            })
        })
        .map(drop)
    }
}

// PowerPoint prefers the saved custom layout even when the legacy hint
// already says Blank. Only an explicit layout assignment supersedes it.
fn without_binding(slide: &[u8]) -> Result<Option<Vec<u8>>> {
    super::objects::filter(slide, &mut |child| {
        let binding = RecordType::RoundTripContentMasterId12Atom.as_u16();
        Ok((wire::record_type(child)? == binding).then(Vec::new))
    })
}
