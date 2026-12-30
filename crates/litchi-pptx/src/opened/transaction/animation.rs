//! Edit the main animation sequence on physical slide bytes.
mod change;
mod index;
mod media;
mod splice;
mod tags;
use super::Edit;
use crate::animations::unsupported;
use crate::animations::{self, Limits, Playback, Sequence};
use crate::opened::xml;
use crate::{Error, Result};
pub use media::{MediaPlayback, MediaPlaybackChange};
use std::collections::{BTreeSet, HashMap};

fn read(xml: &[u8], limits: Limits) -> Result<(Vec<Playback>, String)> {
    let seq = Sequence::parse_slide_xml(xml, limits)?;
    let raw = seq
        .preserved_timing_xml()
        .unwrap_or_default()
        .trim_start()
        .to_owned();
    Ok((targets(seq)?, raw))
}

#[inline(never)]
fn has_timing(xml: &[u8]) -> bool {
    memchr::memmem::find(xml, b"timing").is_some()
}

fn targets(seq: Sequence) -> Result<Vec<Playback>> {
    let repairs = seq.tolerance_report();
    if repairs.unrecorded() != 0
        || repairs
            .defects()
            .iter()
            .any(|d| seq.animations.iter().any(|e| e.shape_id == d.context))
    {
        return Err(unsupported());
    }
    Ok(seq.into_playback())
}

fn replace(
    xml: &[u8],
    raw: &str,
    old: &[Playback],
    next: &[Playback],
    limits: Limits,
    media: bool,
) -> Result<Vec<u8>> {
    let start = crate::presentation::transition::timing_position(xml)?;
    if !xml[start..].starts_with(raw.as_bytes()) {
        return Err(unsupported());
    }
    let range = start..start + raw.len();
    let split = next
        .iter()
        .position(|p| p.timing.order == 0)
        .unwrap_or(next.len());
    let (kept, new) = next.split_at(split);
    let added = numbered(kept, new);
    // The order of the effects in the new tree.
    let at = append_position(kept);
    let all = [&kept[..at], &added, &kept[at..]].concat();
    let replacement = if raw.is_empty() || matches!(raw, "<p:timing/>" | "<p:timing></p:timing>") {
        animations::render(&added, limits.max_output_bytes)?.into_bytes()
    } else {
        index::Index::read(raw.as_bytes())
            .and_then(|ix| ix.splice(old, kept, &added, &all, limits.max_output_bytes, media))
            .map_err(index::Issue::error)?
    };
    if xml.len() - raw.len() + replacement.len() > limits.max_output_bytes {
        return Err(unsupported());
    }
    let (out, _) = xml::splice(xml, &range, range.clone(), &replacement)?;
    let parsed = targets(Sequence::parse_slide_xml(&out, limits)?)?;
    let same = parsed.len() == all.len()
        && parsed.into_iter().zip(&all).all(|(mut p, expected)| {
            p.timing.order = expected.timing.order;
            p == *expected
        });
    if !same {
        return Err(unsupported());
    }
    Ok(out)
}

/// Number the builds of the new effects. As in PowerPoint, the paragraphs of a
/// shape share one build for each class, and a second effect of a paragraph
/// starts another. Every effect of a whole shape has a build of its own.
fn numbered(kept: &[Playback], new: &[Playback]) -> Vec<Playback> {
    /// The first unused identifier of a shape and its latest paragraph build
    /// of each class.
    struct Shape<'a> {
        id: u32,
        free: u32,
        builds: Vec<(&'a str, u32, Vec<(u32, u32)>)>,
    }
    let mut added = new.to_vec();
    let mut shapes = Vec::<Shape<'_>>::new();
    for (i, p) in kept.iter().chain(new).enumerate() {
        let Some(id) = p.timing.group_id else {
            continue;
        };
        let shape = p.timing.shape_id;
        let at = shapes.iter().position(|s| s.id == shape);
        let at = at.unwrap_or_else(|| {
            shapes.push(Shape {
                id: shape,
                free: 0,
                builds: Vec::new(),
            });
            shapes.len() - 1
        });
        let shape = &mut shapes[at];
        let class = p.timing.effect.preset_class();
        let range = p.paragraph.zip(p.paragraph_end);
        let at = shape.builds.iter().position(|b| b.0 == class);
        let id = match (i.checked_sub(kept.len()), range, at) {
            (None, ..) => id.value(),
            (_, Some((from, to)), Some(at))
                if !shape.builds[at].2.iter().any(|r| r.0 <= to && from <= r.1) =>
            {
                shape.builds[at].1
            },
            _ => shape.free,
        };
        shape.free = shape.free.max(id.saturating_add(1));
        if let Some(i) = i.checked_sub(kept.len()) {
            added[i].timing.group_id = Some(id.into());
        }
        if let Some(range) = range
            && p.timing.sequence_context == animations::SequenceContext::Main
        {
            match at.map(|at| &mut shape.builds[at]) {
                Some(build) if build.1 == id => build.2.push(range),
                Some(build) => *build = (class, id, vec![range]),
                None => shape.builds.push((class, id, vec![range])),
            }
        }
    }
    added
}

fn append_position(effects: &[Playback]) -> usize {
    effects
        .iter()
        .rposition(|p| p.timing.sequence_context == animations::SequenceContext::Main)
        .map_or(effects.len(), |i| i + 1)
}

impl Edit {
    /// Replace the slide's main sequence, checking the original tree and every target.
    ///
    /// # Errors
    /// Refuses protection, unknown timing markup and unrepresentable effects.
    pub fn set_animations(&mut self, slide: usize, effects: &[Playback]) -> Result<bool> {
        let selected = self.resolve_slide(slide.into())?;
        let owner = self.working.get_part(&selected.part_name)?;
        let limits = self
            .semantic_limits()
            .animations()
            .constrained_by_source(self.working.read_limits());
        let (old, raw) = read(owner.blob(), limits)?;
        if old == effects {
            return Ok(false);
        }
        self.refuse_protected()?;
        let xml = replace(owner.blob(), &raw, &old, effects, limits, false)?;
        crate::shape::Scene::read(&xml, self.semantic_limits().shape())?;
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(xml);
        self.preserve_timing(&selected.part_name);
        Ok(true)
    }

    pub(super) fn refuse_protected(&self) -> Result<()> {
        let main = self
            .working
            .get_part(&self.source_ref()?.presentation_name)?;
        if crate::presentation::transition::presentation_is_protected(
            main.blob(),
            crate::presentation_properties::metadata::protection::Limits::from_source_limits(
                self.working.read_limits(),
            ),
        )? {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::Protected,
                "edit_animation",
                "the presentation is modification protected",
            ));
        }
        Ok(())
    }

    // Call only after the final slide payload has passed a complete scene
    // read. Compaction would rewrite whitespace even within opaque timing.
    pub(super) fn preserve_timing(&mut self, part: &litchi_opc::PackURI) {
        self.note_scene_read(part);
        if let Some(read) = self.scene_read.get_mut(part) {
            read.preserve_xml = true;
        }
    }
}

pub(in crate::opened) fn remove(
    xml: &[u8],
    candidate: &[u8],
    ids: &BTreeSet<u32>,
    max: usize,
) -> Result<Vec<u8>> {
    let limits = Limits {
        max_output_bytes: max.min(Limits::DEFAULT.max_output_bytes),
        ..Limits::DEFAULT
    };
    // The player of a removed clip goes before the effects of the shapes.
    let detached = media::detach(xml, candidate, ids, limits)?;
    let (xml, candidate) = detached
        .as_ref()
        .map_or((xml, candidate), |(xml, candidate)| (xml, candidate));
    let (old, raw) = read(xml, limits)?;
    let mut next = old.clone();
    let len = next.len();
    next.retain(|e| !ids.contains(&e.timing.shape_id)
        && !matches!(e.timing.sequence_context,
            animations::SequenceContext::Interactive {trigger_shape_id, ..} if ids.contains(&trigger_shape_id)));
    if len == next.len() {
        return match detached {
            Some((_, candidate)) => Ok(candidate),
            None => Err(unsupported()),
        };
    }
    replace(candidate, &raw, &old, &next, limits, true)
}

pub(super) fn copy(
    source: &[u8],
    dest: &mut Vec<u8>,
    map: &HashMap<u32, u32>,
    limits: Limits,
) -> Result<bool> {
    if !has_timing(source) {
        return Ok(false);
    }
    // An unrelated OLE preview can use shape ID zero. It has no bearing
    // on a copy when no timing target refers to the selected drawing.
    let mut selected = false;
    super::visit_shape_ids(source, |_| {}, |id| selected |= map.contains_key(&id))?;
    if !selected {
        return Ok(false);
    }
    let sequence = Sequence::parse_slide_xml(source, limits)?;
    if media::copy_playback(
        sequence
            .preserved_timing_xml()
            .unwrap_or_default()
            .trim_start(),
        dest,
        map,
        limits,
    )? {
        return Ok(true);
    }
    if !sequence
        .animations
        .iter()
        .any(|e| map.contains_key(&e.shape_id))
    {
        return Ok(false);
    }
    let effects = targets(sequence)?;
    let (old, raw) = read(dest, limits)?;
    let mut next = old.clone();
    for mut e in effects {
        if let Some(id) = map.get(&e.timing.shape_id) {
            e.timing.shape_id = *id;
            e.timing.order = 0;
            next.push(e);
        }
    }
    *dest = replace(dest, &raw, &old, &next, limits, false)?;
    Ok(true)
}

/// The timing splice must account for all removed identities. The ordinary
/// connector and unknown-reference checks still run on the actual result.
pub(in crate::opened) fn remove_targets(
    xml: &[u8],
    candidate: Vec<u8>,
    ids: &BTreeSet<u32>,
    max: usize,
) -> Result<Vec<u8>> {
    if let Err(err) = xml::validate_shape_removal_dependencies(&candidate, ids) {
        if !has_timing(&candidate) {
            return Err(err);
        }
        let next = remove(xml, &candidate, ids, max).map_err(|_| err)?;
        xml::validate_shape_removal_dependencies(&next, ids)?;
        return Ok(next);
    }
    Ok(candidate)
}
