//! Resolve bindings against the original shape tree, before any ordinals change.
use super::{Pptx, Result, Target, TreeContainer};
use litchi_core::Position;
use litchi_pptx::animations::SequenceContext;
use litchi_pptx::shape::Shape;
use litchi_pptx::shape::appearance::{Appearance, Attribute};
use std::collections::HashSet;

type Ends = Vec<(Position, [bool; 2])>;

#[derive(Default)]
pub(super) struct Dependencies {
    pub(super) warnings: Vec<String>,
    pub(super) connectors: Vec<(TreeContainer, Ends)>,
}

impl Dependencies {
    pub(super) fn collect(file: &Pptx, positions: &[Target]) -> Result<Self> {
        let mut result = Self::default();
        for group in positions.chunk_by(|a, b| {
            matches!((a, b), (Target::Shape { owner: a, .. }, Target::Shape { owner: b, .. }) if a == b)
        }) {
            let Target::Shape { owner, .. } = group[0] else {
                continue;
            };
            let scene = owner.scene(file)?;
            let xml = litchi_pptx::shape::owned::raw::xml(&scene);
            let timing = memchr::memmem::find(xml, b"spTgt").is_some();
            let connected = memchr::memmem::find(xml, b"stCxn").is_some()
                || memchr::memmem::find(xml, b"endCxn").is_some();
            if !timing && !connected {
                continue;
            }
            let mut removed = HashSet::new();
            let mut ids = HashSet::new();
            let mut targets = group.iter().peekable();
            for shape in scene.iter() {
                let position = shape.position().get();
                if targets.next_if(|t| **t == Target::Shape { owner, position }).is_some()
                    || shape.parent().is_some_and(|p| removed.contains(&p.position().get()))
                {
                    removed.insert(position);
                    ids.extend(shape.view().id());
                }
            }
            let mut ends_by_shape = Vec::new();
            for shape in scene.views() {
                let position = shape.common().index();
                // A binding names an ID, not a position. It cannot be detached
                // on behalf of one drawing while another still owns that ID.
                if !removed.contains(&position) && shape.id().is_some_and(|id| ids.contains(&id)) {
                    return Err(super::error(
                        crate::Code::UnsupportedCapability,
                        "the drawing shares its ID with a retained drawing. Resolve the duplicate ID before removal",
                    ));
                }
                if !connected || !matches!(shape, Shape::Connector(_)) {
                    continue;
                }
                let mut ends = [false; 2];
                for attr in Appearance::attributes(&shape.self_contained_xml()?)? {
                    let (end, id) = match attr {
                        Attribute::StartConnection(id, _) => (0, id),
                        Attribute::EndConnection(id, _) => (1, id),
                        _ => continue,
                    };
                    if ids.contains(&id) {
                        ends[end] = true;
                        if removed.contains(&position) {
                            continue;
                        }
                        result.warnings.push(format!(
                            "Detached connector {:?} on {} from shape {id}.",
                            shape.name().unwrap_or(""),
                            owner.path()?
                        ));
                    }
                }
                if ends != [false; 2] {
                    ends_by_shape.push((Position::new(position), ends));
                }
            }
            if !ends_by_shape.is_empty() {
                result.connectors.push((owner, ends_by_shape));
            }
            if timing && let Some(slide) = owner.slide() {
                let slide = slide as usize;
                // This read only names effects in warnings. A broken unrelated
                // sequence must not block the native removal, which independently
                // checks every reference and refuses uneditable target timing.
                let effects = match file.animation_effects(slide) {
                    Ok(effects) => effects,
                    Err(e) if e.code() == crate::Code::CorruptFile => continue,
                    Err(e) => return Err(e),
                };
                for (index, effect) in effects.iter().enumerate() {
                    let id = effect.timing.shape_id;
                    if let SequenceContext::Interactive {
                        trigger_shape_id, ..
                    } = effect.timing.sequence_context
                        && ids.contains(&trigger_shape_id)
                    {
                        result.warnings.push(format!(
                            "Removed click trigger on slide {}, shape {trigger_shape_id}, and animation {} of shape {id}.",
                            slide + 1,
                            index + 1
                        ));
                    } else if ids.contains(&id) {
                        result.warnings.push(format!(
                            "Removed animation {} on slide {}, shape {id}, because its target no longer survives.",
                            index + 1,
                            slide + 1
                        ));
                    }
                }
            }
        }
        Ok(result)
    }
}
