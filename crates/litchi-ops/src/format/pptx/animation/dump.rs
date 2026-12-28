//! Remap original shape IDs to replay ordinals after layout placeholder pruning.
use super::super::Node;
use super::*;
use crate::Key;

#[inline(never)]
fn find(xml: &[u8], needle: &[u8]) -> Option<usize> {
    memchr::memmem::find(xml, needle)
}

impl Node<'_> {
    pub(crate) fn has_timing(&self) -> bool {
        let Item::Slide(s) = self.item() else {
            return false;
        };
        s.scene(self.file()).is_ok_and(|scene| {
            find(litchi_pptx::shape::owned::raw::xml(scene), b"timing").is_some()
        })
    }

    /// The bytes of a slide before its timing, and from there on.
    pub(crate) fn replay_sizes(&self) -> Option<(usize, usize)> {
        let Item::Slide(slide) = self.item() else {
            return None;
        };
        let scene = slide.scene(self.file()).ok()?;
        let xml = litchi_pptx::shape::owned::raw::xml(scene);
        let content = find(xml, b"<p:timing").unwrap_or(xml.len());
        Some((content, xml.len() - content))
    }

    pub(crate) fn dump_animations(
        &self,
        emit: &mut dyn FnMut(u32, Option<u32>, Props<'static>) -> bool,
    ) -> bool {
        let Item::Slide(slide) = self.item() else {
            return false;
        };
        let Ok(scene) = slide.scene(self.file()) else {
            return false;
        };
        let xml = litchi_pptx::shape::owned::raw::xml(scene);
        if find(xml, b"presetID").is_none() {
            return false;
        }
        let Ok(effects) = Playback::read(
            xml,
            litchi_pptx::animations::Limits::from_source(self.file().0.ooxml_limits),
        ) else {
            return false;
        };
        let mut complete = !effects.is_empty();
        // One generated effect can use as many as 100 timing events. Keep
        // the complete chain inside both the reader and retained XML budgets.
        let limits = litchi_pptx::animations::Limits::from_source(self.file().0.ooxml_limits);
        if effects.len().saturating_mul(100) > limits.max_nodes
            || effects.len().saturating_mul(2700).saturating_add(xml.len())
                > limits.max_output_bytes.min(8 * 1024 * 1024)
        {
            return false;
        }
        for p in effects.iter() {
            if p.paragraph_end != p.paragraph
                || p.timing.sequence_context != litchi_pptx::animations::SequenceContext::Main
            {
                complete = false;
                continue;
            }
            let mut props = Props::new();
            for (i, k) in KEYS.iter().enumerate() {
                // Custom paths already replay through motionPath.
                if k.access.add
                    && k.name != "d"
                    && let Some(v) = value(p, i)
                {
                    props.push(Key::wire(k.name), v.to_string());
                }
            }
            let mut check = new_effect(p.timing.shape_id, p.paragraph, None);
            if props::apply(&mut check, &props).is_err()
                || check.timing.effect != p.timing.effect
                || !emit(p.timing.shape_id, p.paragraph, props)
            {
                complete = false;
            }
        }
        complete
    }
}
