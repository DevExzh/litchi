//! Change a connector and the solver records owned by its slide together.
use super::{Error, PackageError, Position, Refusal, Result, Transaction, blank, records};
use crate::{RecordType, odraw, record_wire as wire, text_edit::Target};
use geometry::Frame;
use litchi_odraw::rule::{self, Connector, Rule};
use std::collections::HashMap;

mod geometry;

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
        element: "drawing removal",
        reason,
    })
}

const ANIMATED: &str = "remove the animations and links of this shape first";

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
// A removal also drops the constraints referring to the removed frame.
fn solver(slide: &[u8], id: u32, ends: Option<Ends>) -> Result<Vec<u8>> {
    let dg = drawing(slide)?;
    let existing = blank::find_nested(dg, &[SOLVER])?;
    let mut rules = Vec::new();
    let mut count = 0u16;
    let mut high = 0;
    let mut found = false;
    if let Some(old) = existing {
        for child in wire::children(old)? {
            let child = child?;
            if child.len() >= 12 {
                high = high.max(super::read_payload_u32(child, 8)?);
            }
            if let Rule::Connector(c) =
                rule::parse(child, odraw::Limits::default()).map_err(PackageError::from)?
            {
                if ends.is_none() && [c.start_shape_id(), c.end_shape_id()].contains(&id) {
                    continue;
                }
                if c.connector_shape_id() == id {
                    if found {
                        return Err(unsupported());
                    }
                    found = true;
                    if let Some(sites) = ends.filter(|s| *s != [None; 2]) {
                        write_rule(&mut rules, c.rule_id(), id, sites)?;
                        count += 1;
                    }
                    continue;
                }
            }
            if count >= 4095 {
                return Err(unsupported());
            }
            rules.extend_from_slice(child);
            count += 1;
        }
    }
    if !found && let Some(sites) = ends.filter(|s| *s != [None; 2]) {
        write_rule(
            &mut rules,
            high.checked_add(1).ok_or_else(unsupported)?,
            id,
            sites,
        )?;
        count += 1;
    }
    if count > 4095 {
        return Err(unsupported());
    }
    if existing.is_none() && count == 0 {
        return Ok(slide.to_vec());
    }
    let mut data = Vec::with_capacity(dg.len());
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

impl Transaction {
    pub(crate) fn connect(
        &mut self,
        target: Target,
        ends: [Option<(u32, ConnectionSite)>; 2],
        axes: [Option<i32>; 4],
        flips: [Option<bool>; 2],
    ) -> Result<()> {
        let slide = target.slide();
        self.require_position(slide)?;
        let persist = self.document.slides()?[slide.get()].persist_id();
        let pos = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or_else(unsupported)?;
        let reader = self.working_presentation()?;
        let page = reader.slide_at(pos)?.ok_or_else(unsupported)?;
        let id = page
            .shapes()?
            .get(target.shape().get())
            .and_then(|s| s.as_line())
            .ok_or_else(unsupported)?
            .id();
        let art = page.officeart_drawing()?.ok_or_else(unsupported)?;
        let mut frames = HashMap::new();
        frames.insert(id, None);
        for &(other, site) in ends.iter().flatten() {
            if other == id {
                return Err(unsupported());
            }
            if !matches!(site, ConnectionSite::Fixed(_)) {
                frames.insert(other, None);
            }
        }
        Frame::collect(art.shapes(), &mut frames, None)?;
        let line = frames[&id].ok_or_else(unsupported)?;
        let mut points = line.ends();
        let targets = ends.map(|end| end.and_then(|(id, _)| frames.get(&id).copied().flatten()));
        let mut sites = [None; 2];
        for (i, end) in ends.into_iter().enumerate() {
            if let Some((other, site)) = end {
                if targets[i].is_none() && !matches!(site, ConnectionSite::Fixed(_)) {
                    return Err(Error::Refused(Refusal::UnsupportedElement {
                        element: ["from", "to"][i],
                        reason: "the target has no usable connection frame",
                    }));
                }
                let opposite = targets[1 - i].map_or(points[1 - i], |f| f.center);
                let (idx, point) = targets[i].unwrap_or(line).site(site, opposite);
                if let Some(p) = point {
                    points[i] = p;
                }
                sites[i] = Some((other, idx));
            }
        }
        self.stage_records(Some(slide), false, |view| {
            let old = view.slide.ok_or_else(unsupported)?.bytes;
            let updated = crate::hyperlink::edit::rewrite_slide_shape(old, id, &mut |shape| {
                line.place(shape, points, axes, flips)
            })?;
            Ok(records::Replacement {
                slide: Some(solver(&updated, id, Some(sites))?),
                document: None,
            })
        })
        .map(drop)
    }

    pub(crate) fn remove_drawing(&mut self, slide: Position, id: u32) -> Result<()> {
        self.require_position(slide)?;
        let persist = self.document.slides()?[slide.get()].persist_id();
        let pos = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or_else(unsupported)?;
        let reader = self.working_presentation()?;
        let page = reader.slide_at(pos)?.ok_or_else(unsupported)?;
        use crate::shapes::ShapeEnum;
        if !page.shapes()?.iter().any(|s| {
            s.id() == id
                && matches!(
                    s,
                    ShapeEnum::Line(_) | ShapeEnum::AutoShape(_) | ShapeEnum::TextBox(_)
                )
        }) {
            return Err(fixed(
                "only lines, connectors and text shapes directly on a slide can be removed",
            ));
        }
        let refs = super::scan_slide_relationships(page.record())?;
        if refs.other_shape_reference_ids.contains(&id)
            || page.animations()?.iter().any(|a| a.shape_id == id)
        {
            return Err(fixed(ANIMATED));
        }
        self.stage_records(Some(slide), true, |view| {
            let old = view.slide.ok_or_else(unsupported)?.bytes;
            // BuildAtom and VisualShapeAtom both carry the shape ID at
            // offset 8 in their payload. Do not refuse unrelated animations.
            for child in wire::children(old)? {
                let child = child?;
                if matches!(
                    RecordType::from(wire::record_type(child)?),
                    RecordType::ProgTags | RecordType::BuildList
                ) && child.windows(20).any(|w| {
                    w[16..] == id.to_le_bytes()
                        && matches!(
                            RecordType::from(u16::from_le_bytes([w[2], w[3]])),
                            RecordType::VisualShapeAtom | RecordType::BuildAtom
                        )
                }) {
                    return Err(fixed(ANIMATED));
                }
            }
            let dg = drawing(old)?;
            let fdg = blank::find_nested(dg, &[0xf008])?.ok_or_else(unsupported)?;
            let count = super::read_payload_u32(fdg, 8)?
                .checked_sub(1)
                .ok_or_else(unsupported)?;
            let (document, _) = blank::resize_drawing(
                view.document.ok_or_else(unsupported)?,
                u32::from(wire::record_instance(fdg)?),
                blank::Resize::Table(&refs.shape_ids, -1),
            )?;
            let mut data = wire::payload(fdg)?.to_vec();
            data[..4].copy_from_slice(&count.to_le_bytes());
            let next =
                crate::hyperlink::edit::rewrite_slide_shape(old, id, &mut |_| Ok(Vec::new()))?;
            let updated = blank::replace_nested(&next, &[DRAWING[0], DRAWING[1], 0xf008], &data)?;
            let released =
                super::drawing::pictures::release_slots(&reader, Some(&document), old, &updated)?;
            Ok(records::Replacement {
                slide: Some(solver(&updated, id, None)?),
                document: Some(released.unwrap_or(document)),
            })
        })
        .map(drop)
    }
}

// Handle every incident rule in one pass over the group. The untouched
// endpoint can be free, so recover it from the actual flipped frame.
pub(crate) fn follow(slide: Vec<u8>, moved: u32, limits: crate::SourceLimits) -> Result<Vec<u8>> {
    let Ok(dg) = drawing(&slide) else {
        return Ok(slide);
    };
    let Ok(Some(solver)) = blank::find_nested(dg, &[SOLVER]) else {
        return Ok(slide);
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
        return Ok(slide);
    }
    let art = odraw::parse_drawing(dg, &limits)?;
    let Some(target) = art.shapes().iter().find(|s| s.id() == moved) else {
        return Ok(slide);
    };
    let mut targets = HashMap::new();
    for (ids, _) in incident.values() {
        for &id in ids {
            if id == moved || !target.children().is_empty() {
                targets.insert(id, None);
            }
        }
    }
    if targets.is_empty() {
        return Ok(slide);
    }
    Frame::collect(std::slice::from_ref(target), &mut targets, None)?;
    let group = blank::find_nested(dg, &[0xf003])?.ok_or_else(unsupported)?;
    let mut output = Vec::with_capacity(group.len());
    let mut lines = HashMap::new();
    for s in art.shapes() {
        if incident.contains_key(&s.id())
            && (s.kind() == odraw::Kind::Connector
                || (s.kind() == odraw::Kind::Line && s.flags().contains(odraw::Flags::CONNECTOR)))
        {
            lines.insert(s.id(), Frame::read(s)?);
        }
    }
    for child in wire::children(group)? {
        let child = child?;
        if wire::record_type(child)? == 0xf004
            && let Some(id) = wire::shape_id_of(child)?
            && let Some(line) = lines.get(&id)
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
            if points == line.ends() {
                output.extend_from_slice(child)
            } else {
                output.extend_from_slice(&line.place(child, points, [None; 4], [None; 2])?);
            }
        } else {
            output.extend_from_slice(child);
        }
    }
    blank::replace_nested(&slide, &[DRAWING[0], DRAWING[1], 0xf003], &output)
}
