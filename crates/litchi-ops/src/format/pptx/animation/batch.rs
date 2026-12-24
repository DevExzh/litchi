//! Consecutive positional adds share a slide index, a timing parse and a patch.
//! Decline the fast path on any error so normal dispatch identifies the item.
use super::*;
use crate::batch::{BatchItem, BatchOp};

type Paths = Vec<Option<Box<Path<'static>>>>;

impl Pptx {
    #[inline(never)]
    pub(in crate::format::pptx) fn direct_animations(
        &self,
        items: &[BatchItem<'_>],
        limits: &SemanticLimits,
    ) -> Option<(Commit, Paths)> {
        let mut slide = None;
        let mut ids = Vec::new();
        let mut effects = Vec::new();
        let mut paths = Vec::new();
        let mut bytes = 0usize;
        for item in items {
            let BatchOp::Add { parent, node } = BatchOp::try_from(item).ok()? else {
                break;
            };
            if !kind(node.kind_name()) || !matches!(node.placement(), None | Some(Placement::End)) {
                break;
            }
            let [s, t] = parent.path().steps() else { break };
            let ([Predicate::Index(n)], [Predicate::Index(i)]) = (s.predicates(), t.predicates())
            else {
                break;
            };
            if !parent.path().is_absolute()
                || !s.name().eq_ignore_ascii_case("slide")
                || !t.name().eq_ignore_ascii_case("shape")
            {
                break;
            }
            if slide.is_none() {
                slide = Some(n.get());
                let scene = self.slide_scene(n.get()).ok()??;
                ids.extend(
                    scene
                        .roots()
                        .filter(|h| super::super::steps::tree_kind(h) == Some(Kind::Shape))
                        .map(|h| h.view().id()),
                );
                effects = self.animation_effects(n.get()).ok()?.to_vec();
            }
            if slide != Some(n.get()) {
                break;
            }
            bytes = bytes.checked_add(charge(node.props(), limits).ok()?)?;
            if bytes > limits.max_staged_bytes() {
                return None;
            }
            let mut effect = new_effect((*ids.get(i.get())?)?, None, None);
            effect.timing.order = effects.len() as u32 + 1;
            props::apply(&mut effect, node.props()).ok()?;
            paths.push(Some(Box::new(path(n.get(), effects.len()))));
            effects.push(effect);
        }
        let mut commit = self.publish_effects(slide?, &effects, limits, None).ok()?;
        commit.operations = paths.len();
        Some((commit, paths))
    }
}
