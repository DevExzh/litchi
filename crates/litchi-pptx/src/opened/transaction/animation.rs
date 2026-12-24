//! Edit the main animation sequence on physical slide bytes.
mod change;
mod index;
mod splice;
use super::Edit;
use crate::animations::unsupported;
use crate::animations::{self, Limits, Playback, Sequence};
use crate::opened::xml;
use crate::{Error, Result};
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
    let mut added = new.to_vec();
    let mut groups = HashMap::<u32, u32>::new();
    for p in kept {
        if let Some(g) = p.timing.group_id {
            let value = groups.entry(p.timing.shape_id).or_default();
            *value = (*value).max(g.value().saturating_add(1));
        }
    }
    for p in &mut added {
        if p.timing.group_id.is_some() {
            let next = groups.entry(p.timing.shape_id).or_default();
            p.timing.group_id = Some((*next).into());
            *next = next.checked_add(1).ok_or_else(unsupported)?;
        }
    }
    let replacement = if raw.is_empty() || matches!(raw, "<p:timing/>" | "<p:timing></p:timing>") {
        animations::render(&added, limits.max_output_bytes)?.into_bytes()
    } else {
        index::Index::read(raw.as_bytes())
            .and_then(|ix| ix.splice(old, kept, &added, limits.max_output_bytes))
            .map_err(index::Issue::error)?
    };
    if xml.len() - raw.len() + replacement.len() > limits.max_output_bytes {
        return Err(unsupported());
    }
    let (out, _) = xml::splice(xml, &range, range.clone(), &replacement)?;
    let parsed = targets(Sequence::parse_slide_xml(&out, limits)?)?;
    if parsed.len() != next.len() {
        return Err(unsupported());
    }
    let mut actual = parsed.into_iter();
    let mut check = |expected: &Playback| -> Result<()> {
        let mut p = actual.next().ok_or_else(unsupported)?;
        p.timing.order = expected.timing.order;
        if &p != expected {
            return Err(unsupported());
        }
        Ok(())
    };
    let at = append_position(kept);
    for p in kept[..at].iter().chain(&added).chain(&kept[at..]) {
        check(p)?;
    }
    Ok(out)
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
        let xml = replace(owner.blob(), &raw, &old, effects, limits)?;
        crate::shape::Scene::read(&xml, self.semantic_limits().shape())?;
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(xml);
        self.preserve_timing(&selected.part_name);
        Ok(true)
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
    let (old, raw) = read(xml, limits)?;
    let mut next = old.clone();
    let len = next.len();
    next.retain(|e| !ids.contains(&e.timing.shape_id));
    if len == next.len() {
        return Err(unsupported());
    }
    replace(candidate, &raw, &old, &next, limits)
}

pub(super) fn copy(
    source: &[u8],
    dest: &mut Vec<u8>,
    map: &HashMap<u32, u32>,
    limits: Limits,
) -> Result<bool> {
    if memchr::memmem::find(source, b"timing").is_none() {
        return Ok(false);
    }
    let sequence = Sequence::parse_slide_xml(source, limits)?;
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
    *dest = replace(dest, &raw, &old, &next, limits)?;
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
        if memchr::memmem::find(&candidate, b"timing").is_none() {
            return Err(err);
        }
        let next = remove(xml, &candidate, ids, max).map_err(|_| err)?;
        xml::validate_shape_removal_dependencies(&next, ids)?;
        return Ok(next);
    }
    Ok(candidate)
}
