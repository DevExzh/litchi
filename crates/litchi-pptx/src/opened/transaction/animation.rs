//! Replace only a reproducible main sequence. Unknown behaviors, media,
//! timing extensions and interactive sequences must never be flattened.
use super::{Edit, Part};
use crate::animations::{self, Limits, Playback, Sequence};
use crate::opened::xml;
use crate::{Error, Result};
use std::collections::{BTreeSet, HashMap};

fn read(xml: &[u8], limits: Limits) -> Result<Vec<Playback>> {
    let seq = Sequence::parse_slide_xml_strict(xml, limits)?;
    let raw = seq.preserved_timing_xml().unwrap_or_default().to_owned();
    let effects = seq.into_playback();
    if animations::render(&effects, limits.max_output_bytes)? != raw {
        return Err(animations::unsupported());
    }
    Ok(effects)
}

fn replace(xml: &[u8], old: &[Playback], effects: &[Playback], limits: Limits) -> Result<Vec<u8>> {
    let start = crate::presentation::transition::timing_position(xml)?;
    let raw = animations::render(old, limits.max_output_bytes)?;
    if !xml[start..].starts_with(raw.as_bytes()) {
        return Err(animations::unsupported());
    }
    let range = start..start + raw.len();
    let replacement = animations::render(effects, limits.max_output_bytes)?;
    if xml.len() - raw.len() + replacement.len() > limits.max_output_bytes {
        return Err(animations::unsupported());
    }
    let (out, _) = xml::splice(xml, &range, range.clone(), replacement.as_bytes())?;
    let parsed = Sequence::parse_slide_xml_strict(&out, limits)?.into_playback();
    if parsed != effects {
        return Err(animations::unsupported());
    }
    Ok(out)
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
        let old = read(owner.blob(), limits)?;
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
        let xml = replace(owner.blob(), &old, effects, limits)?;
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(xml);
        Ok(true)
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
        ..Default::default()
    };
    let old = read(xml, limits)?;
    let mut next = old.clone();
    next.retain(|e| !ids.contains(&e.timing.shape_id));
    if old.len() == next.len() {
        return Err(animations::unsupported());
    }
    renumber(&mut next);
    replace(candidate, &old, &next, limits)
}

pub(crate) fn renumber(effects: &mut [Playback]) {
    for (index, e) in effects.iter_mut().enumerate() {
        e.timing.order = index as u32 + 1;
    }
}

pub(super) fn copy(
    source: &[u8],
    dest: &mut Vec<u8>,
    map: &HashMap<u32, u32>,
    limits: Limits,
) -> Result<()> {
    if memchr::memmem::find(source, b"timing").is_none() {
        return Ok(());
    }
    let effects = read(source, limits)?;
    let old = read(dest, limits)?;
    let mut next = old.clone();
    for mut e in effects {
        if let Some(id) = map.get(&e.timing.shape_id) {
            e.timing.shape_id = *id;
            next.push(e);
        }
    }
    if next.len() != old.len() {
        renumber(&mut next);
        *dest = replace(dest, &old, &next, limits)?;
    }
    Ok(())
}
