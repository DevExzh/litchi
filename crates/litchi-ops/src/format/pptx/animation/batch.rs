//! Consecutive animation commands share one native transaction across slides.
//! The first command that cannot join ends the group; it and the commands
//! after it go through the usual item dispatch, as does a refused commit.
use super::*;
use crate::batch::{BatchItem, BatchOp};

type Paths = Vec<Option<Box<Path<'static>>>>;

/// The effects a slide has after the commands so far.
struct Plan {
    slide: usize,
    effects: Vec<Playback>,
    /// Effects removed from the start stay until the commit.
    first: usize,
    main_end: usize,
}

fn index(step: &Step<'_>, name: fn(&str) -> bool) -> Option<usize> {
    match step.predicates() {
        [Predicate::Index(n)] if name(step.name()) => Some(n.get()),
        _ => None,
    }
}

pub(in crate::format::pptx) fn candidate(item: &BatchItem<'_>) -> bool {
    item.kind.as_deref().is_some_and(kind)
        || item
            .path
            .as_deref()
            .is_some_and(|p| p.contains("/animation["))
}

impl Pptx {
    #[inline(never)]
    pub(in crate::format::pptx) fn direct_animations(
        &self,
        items: &[BatchItem<'_>],
        limits: &SemanticLimits,
    ) -> Option<(Commit, Paths)> {
        let mut plans = Vec::new();
        let mut paths = Vec::new();
        let mut bytes = 0;
        for item in items {
            let Some(path) = self.stage(&mut plans, &mut bytes, item, limits) else {
                break;
            };
            paths.push(path);
        }
        if paths.is_empty() {
            return None;
        }
        let source = self.editable_owner().ok()?;
        let base = self.eager_base(&source).ok()?;
        let mut edit = base
            .edit_with_options(opened_edit_options(limits.max_snapshot_bytes()))
            .ok()?;
        for plan in plans {
            edit.set_animations(plan.slide, &plan.effects[plan.first..])
                .ok()?;
        }
        let mut commit = self.commit_native(source, edit).ok()?;
        commit.operations = paths.len();
        Some((commit, paths))
    }

    /// Add one command to the plans, or leave them as they are.
    fn stage(
        &self,
        plans: &mut Vec<Plan>,
        bytes: &mut usize,
        item: &BatchItem<'_>,
        limits: &SemanticLimits,
    ) -> Option<Option<Box<Path<'static>>>> {
        let op = BatchOp::try_from(item).ok()?;
        let (target, props) = match &op {
            BatchOp::Add { parent, node }
                if kind(node.kind_name())
                    && matches!(node.placement(), None | Some(Placement::End)) =>
            {
                let (slide, effect) = self.new_effect_on(parent, node.props(), limits).ok()?;
                spend(bytes, node.props(), limits)?;
                let plan = self.plan(plans, slide)?;
                plan.effects.push(effect);
                plan.main_end += 1;
                return Some(Some(Box::new(path(slide, plan.main_end - 1))));
            },
            BatchOp::Set { target, props } => (target, Some(props.as_ref())),
            BatchOp::Remove { target } => (target, None),
            _ => return None,
        };
        let target = target.path()?.path();
        let [slide, effect] = target.steps() else {
            return None;
        };
        let slide = index(slide, |s| s.eq_ignore_ascii_case("slide"))?;
        let ordinal = index(effect, kind)?;
        if !target.is_absolute() {
            return None;
        }
        let plan = self.plan(plans, slide)?;
        let at = plan.first.checked_add(ordinal)?;
        let effect = plan.effects.get_mut(at)?;
        if let Some(props) = props {
            let mut next = effect.clone();
            props::apply(&mut next, props).ok()?;
            if *effect == next {
                return None;
            }
            spend(bytes, props, limits)?;
            *effect = next;
        } else if ordinal == 0 {
            plan.first += 1;
        } else if at + 1 == plan.effects.len() {
            plan.effects.pop();
        } else {
            return None;
        }
        Some(None)
    }

    fn plan<'p>(&self, plans: &'p mut Vec<Plan>, slide: usize) -> Option<&'p mut Plan> {
        // Commands mostly stay on the slide of the one before.
        let at = match plans.iter().rposition(|p| p.slide == slide) {
            Some(at) => at,
            None => {
                let effects = self.animation_effects(slide).ok()?.to_vec();
                plans.push(Plan {
                    slide,
                    first: 0,
                    main_end: append_at(&effects),
                    effects,
                });
                plans.len() - 1
            },
        };
        plans.get_mut(at)
    }
}

/// Charge the assignments of one more command to the budget of the group.
fn spend(bytes: &mut usize, props: &Props<'_>, limits: &SemanticLimits) -> Option<()> {
    let total = bytes.checked_add(charge(props, limits).ok()?)?;
    if total > limits.max_staged_bytes() {
        return None;
    }
    *bytes = total;
    Some(())
}
