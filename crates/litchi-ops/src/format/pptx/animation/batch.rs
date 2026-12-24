//! Consecutive animation commands share one native transaction across slides.
//! Any admission or publication failure goes through the usual item dispatch.
use super::super::node::TreeItem;
use super::*;
use crate::batch::{BatchItem, BatchOp};
use std::collections::HashMap;

type Paths = Vec<Option<Box<Path<'static>>>>;
#[derive(Default)]
struct Plan {
    objects: [Vec<TreeItem>; 3],
    effects: Vec<Playback>,
    first: usize,
    main_end: usize,
}

fn slot(k: Kind) -> usize {
    match k {
        Kind::Picture => 1,
        Kind::Chart => 2,
        _ => 0,
    }
}

fn index(step: &Step<'_>) -> Option<usize> {
    let [Predicate::Index(n)] = step.predicates() else {
        return None;
    };
    Some(n.get())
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
        let mut plans = Vec::<(usize, Plan)>::new();
        let mut by_slide = HashMap::new();
        let mut paths = Vec::new();
        let mut bytes = 0usize;
        for item in items {
            let op = BatchOp::try_from(item).ok()?;
            let (parent, props, add) = match &op {
                BatchOp::Add { parent, node }
                    if kind(node.kind_name())
                        && matches!(node.placement(), None | Some(Placement::End)) =>
                {
                    (parent, Some(node.props()), true)
                },
                BatchOp::Set { target, props } => (target.path()?, Some(props.as_ref()), false),
                BatchOp::Remove { target } => (target.path()?, None, false),
                _ => break,
            };
            let [slide, t, rest @ ..] = parent.path().steps() else {
                break;
            };
            if !parent.path().is_absolute() || !slide.name().eq_ignore_ascii_case("slide") {
                break;
            }
            let n = index(slide)?;
            let ordinal = index(t)?;
            let pos = *by_slide.entry(n).or_insert(plans.len());
            if pos == plans.len() {
                let mut plan = Plan {
                    effects: self.animation_effects(n).ok()?.to_vec(),
                    ..Default::default()
                };
                plan.main_end = append_at(&plan.effects);
                if add {
                    let scene = self.slide_scene(n).ok()??;
                    for h in scene.roots() {
                        if let Some(k @ (Kind::Shape | Kind::Picture | Kind::Chart)) =
                            super::super::steps::tree_kind(&h)
                        {
                            plan.objects[slot(k)].push(TreeItem::new(n as u32, k, h, 0));
                        }
                    }
                }
                plans.push((n, plan));
            }
            let plan = &mut plans[pos].1;
            if let Some(p) = props {
                bytes = bytes.checked_add(charge(p, limits).ok()?)?;
                if bytes > limits.max_staged_bytes() {
                    return None;
                }
            }
            if add {
                let k = match t.name() {
                    "shape" | "textbox" => Kind::Shape,
                    "picture" => Kind::Picture,
                    "chart" => Kind::Chart,
                    _ => break,
                };
                let tree = plan.objects[slot(k)].get(ordinal)?;
                let paragraph = match rest {
                    [] => None,
                    [step] if k == Kind::Shape && step.name() == "paragraph" => {
                        let p = index(step)?;
                        tree.body().ok()??.paragraphs.get(p)?;
                        Some(p as u32)
                    },
                    _ => break,
                };
                let mut effect = target_effect(tree, paragraph).ok()?;
                props::apply(&mut effect, props?).ok()?;
                paths.push(Some(Box::new(path(n, plan.main_end))));
                plan.main_end += 1;
                plan.effects.push(effect);
            } else if rest.is_empty() && kind(t.name()) {
                let at = plan.first.checked_add(ordinal)?;
                let p = plan.effects.get_mut(at)?;
                if let Some(props) = props {
                    let before = p.clone();
                    props::apply(p, props).ok()?;
                    if *p == before {
                        break;
                    }
                } else if ordinal == 0 {
                    plan.first += 1;
                } else if at + 1 == plan.effects.len() {
                    plan.effects.pop();
                } else {
                    break;
                }
                paths.push(None);
            } else {
                break;
            }
        }
        if paths.is_empty() {
            return None;
        }
        let source = self.editable_owner().ok()?;
        let base = self.eager_base(&source).ok()?;
        let mut edit = base
            .edit_with_options(opened_edit_options(limits.max_snapshot_bytes()))
            .ok()?;
        for (n, plan) in plans {
            edit.set_animations(n, &plan.effects[plan.first..]).ok()?;
        }
        let mut commit = self.commit_native(source, edit).ok()?;
        commit.operations = paths.len();
        Some((commit, paths))
    }
}
