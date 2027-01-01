//! Change a connector and the solver records owned by its slide together.
use super::{Error, PackageError, Position, Refusal, Result, Transaction, blank, records};
use crate::shapes::shape_enum::GroupShape;
use crate::{RecordType, odraw, record_wire as wire, text_edit::Target};
use geometry::Frame;
use litchi_odraw::rule::{self, Connector, Rule};
use std::collections::{BTreeSet, HashMap};

mod adjustments;
mod geometry;
mod group;
pub(super) use group::replace_table;

const DRAWING: &[u16] = &[RecordType::PPDrawing as u16, 0xf002];
const SOLVER: u16 = 0xf005;
type Ends = [Option<(u32, u32)>; 2];

/// A connection site in the target's native OfficeArt site list.
#[derive(Clone, Copy, Debug)]
pub enum ConnectionSite {
    /// Use the edge facing the opposite end.
    Auto,
    /// Move the endpoint to this zero-based site when its position is known.
    Index(u32),
    /// The same for a connector without an earlier endpoint: use a facing edge
    /// when the position of the site is not known, and store the number.
    New(u32),
    /// Retain the previous site if available, falling back to a facing edge.
    Carried(u32),
    /// Retain the drawn point and store this zero-based site.
    Fixed(u32),
    /// Top edge.
    Top,
    /// Left edge.
    Left,
    /// Bottom edge.
    Bottom,
    /// Right edge.
    Right,
    /// Center of the frame.
    Center,
}

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "connector",
        reason: "expected unique drawing identifiers, anchors and solver rules on this slide",
    })
}

fn fixed(reason: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "drawing",
        reason,
    })
}

const ANIMATED: &str = "remove the animations or links targeting this drawing in PowerPoint first";

fn targets_timing(slide: &[u8], selected: &dyn Fn(u32) -> bool) -> Result<bool> {
    // BuildAtom and VisualShapeAtom both carry the shape ID at
    // offset 8 in their payload. Do not refuse unrelated animations.
    let mentions_target = |records: &[u8]| {
        records.windows(20).any(|w| {
            matches!(
                RecordType::from(u16::from_le_bytes([w[2], w[3]])),
                RecordType::VisualShapeAtom | RecordType::BuildAtom
            ) && selected(u32::from_le_bytes([w[16], w[17], w[18], w[19]]))
        })
    };
    for child in wire::children(slide)? {
        let child = child?;
        match RecordType::from(wire::record_type(child)?) {
            RecordType::BuildList if mentions_target(child) => return Ok(true),
            RecordType::ProgTags => {
                for tag in wire::children(child)? {
                    let tag = tag?;
                    if wire::record_type(tag)? == RecordType::ProgBinaryTag.as_u16()
                        && super::objects::tag_version(wire::payload(tag)?) == Some(10)
                        && mentions_target(tag)
                    {
                        return Ok(true);
                    }
                }
            },
            _ => {},
        }
    }
    Ok(false)
}

fn drawing(slide: &[u8]) -> Result<&[u8]> {
    blank::find_nested(slide, DRAWING)?.ok_or_else(unsupported)
}

fn write_rule(out: &mut Vec<u8>, rule: u32, id: u32, ends: Ends) -> Result<()> {
    let [(a, i), (b, j)] = ends.map(|e| e.unwrap_or((0, u32::MAX)));
    Rule::Connector(Connector::new(rule, a, b, id, i, j))
        .write_to(out, odraw::Limits::default())
        .map_err(|_| unsupported())
}

// Preserve rule identifiers, physical order, and the bytes of unrelated rules.
// `ends` holds the new ends by connector, sorted. A removal also drops the
// constraints referring to the removed frame.
fn solver(slide: &[u8], ends: &[(u32, Ends)], removed: Option<&BTreeSet<u32>>) -> Result<Vec<u8>> {
    let dg = drawing(slide)?;
    let existing = blank::find_nested(dg, &[SOLVER])?;
    let mut rules = Vec::new();
    let mut count = 0u16;
    let mut high = 0u32;
    let mut found = vec![false; ends.len()];
    // The count is stored in the instance field of the solver record.
    let next = |count: u16| (count < 4095).then_some(count + 1).ok_or_else(unsupported);
    if let Some(old) = existing {
        for child in wire::children(old)? {
            let child = child?;
            if child.len() >= 12 {
                high = high.max(super::read_payload_u32(child, 8)?);
            }
            if let Rule::Connector(c) =
                rule::parse(child, odraw::Limits::default()).map_err(PackageError::from)?
            {
                let id = c.connector_shape_id();
                if removed.is_some_and(|gone| {
                    [id, c.start_shape_id(), c.end_shape_id()]
                        .iter()
                        .any(|id| gone.contains(id))
                }) {
                    continue;
                }
                if let Ok(at) = ends.binary_search_by_key(&id, |e| e.0) {
                    if std::mem::replace(&mut found[at], true) {
                        return Err(unsupported());
                    }
                    if ends[at].1 != [None; 2] {
                        count = next(count)?;
                        write_rule(&mut rules, c.rule_id(), id, ends[at].1)?;
                    }
                    continue;
                }
            }
            count = next(count)?;
            rules.extend_from_slice(child);
        }
    }
    for (&(id, sites), found) in ends.iter().zip(found) {
        if !found && sites != [None; 2] {
            high = high.checked_add(1).ok_or_else(unsupported)?;
            count = next(count)?;
            write_rule(&mut rules, high, id, sites)?;
        }
    }
    if existing.is_none() && count == 0 {
        return Ok(slide.to_vec());
    }
    let mut data = Vec::with_capacity(dg.len() + rules.len() + wire::HEADER_LEN);
    for child in wire::children(dg)? {
        let child = child?;
        if wire::record_type(child)? != SOLVER {
            data.extend_from_slice(child)
        }
    }
    if count > 0 {
        data.extend_from_slice(&wire::encode(SOLVER, 15, count, &rules)?);
    }
    blank::replace_nested(slide, DRAWING, &data)
}

/// The ends of one connector: shape identifiers with their sites, and values
/// for x, y, width, height and the mirror flags that replace calculated ones.
#[derive(Clone, Copy, Debug)]
pub(super) struct Line {
    pub(super) id: u32,
    pub(super) ends: [Option<(u32, ConnectionSite)>; 2],
    pub(super) axes: [Option<i32>; 4],
    pub(super) flips: [Option<bool>; 2],
}

/// Attach direct connectors of a slide after one look at its drawing.
pub(super) fn attach(
    slide: &[u8],
    lines: &mut [Line],
    limits: crate::SourceLimits,
) -> Result<Vec<u8>> {
    let dg = drawing(slide)?;
    let art = odraw::parse_drawing(dg, &odraw::limits_for_source(limits))?;
    let mut frames = HashMap::new();
    for line in &*lines {
        frames.insert(line.id, None);
        for &(other, site) in line.ends.iter().flatten() {
            if other == line.id {
                return Err(unsupported());
            }
            if !matches!(site, ConnectionSite::Fixed(_)) {
                frames.insert(other, None);
            }
        }
    }
    Frame::collect(art.shapes(), &mut frames, None)?;
    lines.sort_unstable_by_key(|line| line.id);
    let group = blank::find_nested(dg, &[0xf003])?.ok_or_else(unsupported)?;
    let mut output = Vec::with_capacity(group.len());
    let mut rules = vec![(0, [None; 2]); lines.len()];
    for child in wire::children(group)? {
        let child = child?;
        let at = match wire::shape_id_of(child) {
            Ok(Some(id)) if wire::record_type(child)? == 0xf004 => {
                lines.binary_search_by_key(&id, |line| line.id).ok()
            },
            _ => None,
        };
        let Some(at) = at else {
            output.extend_from_slice(child);
            continue;
        };
        let line = &lines[at];
        let frame = frames[&line.id].ok_or_else(unsupported)?;
        let mut points = frame.ends();
        let targets = line
            .ends
            .map(|end| end.and_then(|(id, _)| frames.get(&id).copied().flatten()));
        rules[at].0 = line.id;
        for (i, end) in line.ends.into_iter().enumerate() {
            if let Some((other, site)) = end {
                if targets[i].is_none() && !matches!(site, ConnectionSite::Fixed(_)) {
                    return Err(Error::Refused(Refusal::UnsupportedElement {
                        element: ["from", "to"][i],
                        reason: "the target has no usable connection frame",
                    }));
                }
                let opposite = targets[1 - i].map_or(points[1 - i], |f| f.center);
                let (idx, point) = targets[i].unwrap_or(frame).site(site, opposite);
                if let Some(p) = point {
                    points[i] = p;
                }
                rules[at].1[i] = Some((other, idx));
            }
        }
        output.extend_from_slice(&frame.place(child, points, line.axes, line.flips)?);
    }
    if rules.iter().any(|rule| rule.0 == 0) {
        return Err(unsupported());
    }
    let placed = blank::replace_nested(slide, &[DRAWING[0], DRAWING[1], 0xf003], &output)?;
    solver(&placed, &rules, None)
}

impl Transaction {
    /// The working presentation and the position of a slide in it.
    #[inline(never)]
    pub(super) fn located(&self, slide: Position) -> Result<(crate::Presentation, usize)> {
        self.require_position(slide)?;
        let persist = self.document.slides()?[slide.get()].persist_id();
        let mut slides = self.working.document.slides().iter();
        let at = slides
            .position(|s| s.persist_id() == persist)
            .ok_or_else(unsupported)?;
        Ok((self.working_presentation()?, at))
    }

    pub(crate) fn connect(
        &mut self,
        target: Target,
        ends: [Option<(u32, ConnectionSite)>; 2],
        axes: [Option<i32>; 4],
        flips: [Option<bool>; 2],
    ) -> Result<()> {
        let slide = target.slide();
        let (reader, pos) = self.located(slide)?;
        let page = reader.slide_at(pos)?.ok_or_else(unsupported)?;
        let id = page
            .shapes()?
            .get(target.shape().get())
            .and_then(|s| s.as_line())
            .ok_or_else(unsupported)?
            .id();
        self.stage_records(Some(slide), false, |view| {
            let old = view.slide.ok_or_else(unsupported)?.bytes;
            let mut line = [Line {
                id,
                ends,
                axes,
                flips,
            }];
            Ok(records::Replacement {
                slide: Some(attach(old, &mut line, view.snapshot.limits)?),
                document: None,
            })
        })
        .map(drop)
    }

    pub(crate) fn remove_drawing(&mut self, slide: Position, id: u32) -> Result<()> {
        self.remove_frame(slide, id, false)
    }

    pub(crate) fn ungroup(&mut self, slide: Position, id: u32) -> Result<()> {
        self.remove_frame(slide, id, true)
    }

    fn remove_frame(&mut self, slide: Position, id: u32, promote: bool) -> Result<()> {
        let (reader, pos) = self.located(slide)?;
        let page = reader.slide_at(pos)?.ok_or_else(unsupported)?;
        use crate::shapes::ShapeEnum;
        let shapes = page.shapes()?;
        let mut parents = Vec::new();
        let shape = if let Some(shape) = shapes.iter().find(|s| s.id() == id) {
            shape
        } else {
            group::member::find(shapes, id, &mut parents).ok_or_else(unsupported)?
        };
        let media = shape.as_media_frame().is_some();
        let grouped = matches!(shape, ShapeEnum::Group(_) | ShapeEnum::Table(_));
        if promote && (!parents.is_empty() || shape.as_group().is_none()) {
            return Err(fixed("select a group directly on the slide"));
        }
        let art = if promote {
            page.officeart_drawing()?
        } else {
            None
        };
        let parent = if promote {
            Some(
                art.as_ref()
                    .and_then(|d| d.shapes().iter().find(|s| s.id() == id))
                    .ok_or_else(unsupported)?,
            )
        } else {
            None
        };
        let picture = shape
            .as_picture()
            .is_some_and(|p| p.frame_kind() == crate::shapes::PictureFrameKind::Picture);
        if matches!(shape, ShapeEnum::Placeholder(_)) {
            return Err(fixed(
                "remove a direct slide drawing other than a placeholder",
            ));
        }
        let refs = super::scan_slide_relationships(page.record())?;
        let mut discarded = None;
        self.stage_records(Some(slide), true, |view| {
            let old = view.slide.ok_or_else(unsupported)?.bytes;
            let without_playback = if media {
                use super::drawing::pictures::media::timing;
                let mut cleaned = super::objects::without_playback(old, id)?;
                if cleaned.is_none()
                    && let Ok(Some(ext)) = page.animation_extension()
                    && ext.time_node.is_some()
                {
                    // PowerPoint does not count a poster without a clip.
                    let bound = shape
                        .as_media_frame()
                        .is_some_and(|p| p.external_object_id().is_some());
                    let hash = if bound {
                        crate::animation::Hash10::media(id, timing::legacy(&page, id)?.as_ref())?
                    } else {
                        0
                    };
                    cleaned = Some(timing::rewrite(old, id, hash, None)?);
                }
                cleaned
            } else {
                None
            };
            let old = without_playback.as_deref().unwrap_or(old);
            let mut removed = BTreeSet::new();
            let next = if !parents.is_empty() {
                if records::check_drawing(drawing(old)?, view.snapshot.limits)?
                    != refs.shape_ids.len()
                {
                    return Err(fixed(
                        "repair the duplicate drawing IDs in PowerPoint before removing a member",
                    ));
                }
                group::member::remove(&page, old, &parents, id, &mut removed, view.snapshot.limits)?
            } else if grouped {
                without_group(
                    old,
                    id,
                    view.snapshot.limits,
                    &mut removed,
                    parent.zip(shape.as_group()),
                )?
            } else {
                removed.insert(id);
                crate::hyperlink::edit::rewrite_slide_shape(old, id, &mut |_| Ok(Vec::new()))?
            };
            if !refs.other_shape_reference_ids.is_disjoint(&removed)
                || (!media
                    && page
                        .animations()?
                        .iter()
                        .any(|a| removed.contains(&a.shape_id)))
            {
                return Err(fixed(ANIMATED));
            }
            if targets_timing(old, &|id| removed.contains(&id))? {
                return Err(fixed(ANIMATED));
            }
            let dg = drawing(old)?;
            let fdg = blank::find_nested(dg, &[0xf008])?.ok_or_else(unsupported)?;
            let count = super::read_payload_u32(fdg, 8)?
                .checked_sub(removed.len() as u32)
                .ok_or_else(unsupported)?;
            let (document, _) = blank::resize_drawing(
                view.document.ok_or_else(unsupported)?,
                u32::from(wire::record_instance(fdg)?),
                blank::Resize::Table(&refs.shape_ids, -(removed.len() as i32)),
            )?;
            let mut data = wire::payload(fdg)?.to_vec();
            data[..4].copy_from_slice(&count.to_le_bytes());
            let updated = blank::replace_nested(&next, &[DRAWING[0], DRAWING[1], 0xf008], &data)?;
            let mut freed = Vec::new();
            let released = super::drawing::pictures::release(
                &reader,
                Some(&document),
                old,
                &updated,
                &mut freed,
            )?;
            let mut document = released.unwrap_or(document);
            if (picture || grouped) && !freed.is_empty() {
                discarded = super::drawing::pictures::discard(&reader, &mut document, &freed)?;
            }
            Ok(records::Replacement {
                slide: Some(solver(&updated, &[], Some(&removed))?),
                document: Some(document),
            })
        })?;
        if let Some(rewrite) = discarded {
            self.publish_pages(vec![rewrite])?;
        }
        Ok(())
    }
}

/// Move the ends of the connectors attached to a shape that moved. A
/// connector that cannot follow stays where it is: it never prevents an edit
/// of the shape.
pub(crate) fn follow(slide: Vec<u8>, moved: u32, limits: crate::SourceLimits) -> Vec<u8> {
    match followed(&slide, moved, limits) {
        Ok(Some(updated)) => updated,
        _ => slide,
    }
}

// Handle every incident rule in one pass over the group. The untouched
// endpoint can be free, so recover it from the actual flipped frame.
fn followed(slide: &[u8], moved: u32, limits: crate::SourceLimits) -> Result<Option<Vec<u8>>> {
    let dg = drawing(slide)?;
    let Some(solver) = blank::find_nested(dg, &[SOLVER])? else {
        return Ok(None);
    };
    let mut incident = HashMap::new();
    let limits = odraw::limits_for_source(limits);
    for rule in wire::children(solver)? {
        let rule = rule?;
        if wire::record_type(rule)? != 0xf012 {
            continue;
        }
        let Rule::Connector(c) = rule::parse(rule, limits).map_err(PackageError::from)? else {
            continue;
        };
        let targets = [c.start_shape_id(), c.end_shape_id()];
        if targets.iter().any(|&id| !matches!(id, 0 | u32::MAX)) {
            let indexes = [c.start_connection_site(), c.end_connection_site()];
            incident.insert(c.connector_shape_id(), (targets, indexes));
        }
    }
    if incident.is_empty() {
        return Ok(None);
    }
    let art = odraw::parse_drawing(dg, &limits)?;
    let Some(target) = art.shapes().iter().find(|s| s.id() == moved) else {
        return Ok(None);
    };
    let mut targets = HashMap::new();
    let mut others = HashMap::new();
    let mut lines = Vec::new();
    for (ids, _) in incident.values() {
        for &id in ids {
            others.insert(id, None);
            if id == moved || !target.children().is_empty() {
                targets.insert(id, None);
            }
        }
    }
    if targets.is_empty() {
        return Ok(None);
    }
    Frame::collect(std::slice::from_ref(target), &mut targets, None)?;
    // The connectors themselves, and the shapes at their other ends.
    for s in art.shapes() {
        if incident.contains_key(&s.id())
            && (s.kind() == odraw::Kind::Connector
                || (s.kind() == odraw::Kind::Line && s.flags().contains(odraw::Flags::CONNECTOR)))
        {
            lines.push(s.id());
            others.insert(s.id(), None);
        }
    }
    Frame::collect(art.shapes(), &mut others, None)?;
    let group = blank::find_nested(dg, &[0xf003])?.ok_or_else(unsupported)?;
    let mut output = Vec::with_capacity(group.len());
    for child in wire::children(group)? {
        let child = child?;
        if wire::record_type(child)? == 0xf004
            && let Some(id) = wire::shape_id_of(child)?
            && lines.contains(&id)
            && let Some(Some(line)) = others.get(&id)
        {
            let (ids, indexes) = incident[&id];
            let mut points = line.ends();
            for i in 0..2 {
                if let Some(Some(frame)) = targets.get(&ids[i])
                    && let (_, Some(p)) =
                        frame.site(ConnectionSite::Index(indexes[i]), points[1 - i])
                {
                    points[i] = p;
                }
            }
            let moved = points != line.ends();
            // The box of a rotated connector is rounded. Start from the exact
            // site of the other end again, so that no error adds up.
            for i in 0..2 {
                if let Some(Some(frame)) = others.get(&ids[i])
                    && let (_, Some([x, y])) =
                        frame.site(ConnectionSite::Index(indexes[i]), points[1 - i])
                    && (x - points[i][0]).hypot(y - points[i][1]) < 1.5
                {
                    points[i] = [x, y];
                }
            }
            if moved && let Ok(placed) = line.place(child, points, [None; 4], [None; 2]) {
                output.extend_from_slice(&placed);
            } else {
                output.extend_from_slice(child);
            }
        } else {
            output.extend_from_slice(child);
        }
    }
    blank::replace_nested(slide, &[DRAWING[0], DRAWING[1], 0xf003], &output).map(Some)
}

/// A table is an OfficeArt group too. Count every physical child, including
/// nested groups and divider lines that have no independent public path.
fn without_group(
    slide: &[u8],
    id: u32,
    limits: crate::SourceLimits,
    removed: &mut BTreeSet<u32>,
    promote: Option<(&odraw::Shape<'_>, &GroupShape<'static>)>,
) -> Result<Vec<u8>> {
    let path = &[DRAWING[0], DRAWING[1], 0xf003];
    let root = blank::find_nested(slide, path)?.ok_or_else(unsupported)?;
    let mut out = Vec::with_capacity(root.len());
    for record in wire::children(root)? {
        let record = record?;
        if wire::record_type(record)? == 0xf003 && super::stacking::identity(record)?.0 == id {
            if let Some((group, projected)) = promote {
                removed.insert(id);
                group::promote(record, group, projected, None, &mut out)?;
                continue;
            }
            collect_removed(record, limits, removed)?;
        } else {
            out.extend_from_slice(record);
        }
    }
    if !removed.contains(&id) {
        return Err(fixed("select a group or table directly on the slide"));
    }
    blank::replace_nested(slide, path, &out)
}

fn collect_removed(
    record: &[u8],
    limits: crate::SourceLimits,
    removed: &mut BTreeSet<u32>,
) -> Result<()> {
    records::inspect_shape_atoms(record, limits, |sp| {
        if !removed.insert(super::read_payload_u32(sp, 8)?) {
            return Err(fixed("the group contains duplicate drawing IDs"));
        }
        Ok(())
    })?;
    Ok(())
}
