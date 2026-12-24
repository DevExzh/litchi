//! Resolve effect addresses against the current slide and publish one native edit.
mod batch;
mod dump;
mod motion;
mod props;
mod shorthand;

use super::node::Item;
use super::spec::Kind;
use super::structure::{bound, error};
use super::write::{Commit, opened_edit_options};
use super::{Nav, Pptx};
use crate::path::PathArg;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, Error, NewNode, Placement, Props, Result};
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use litchi_pptx::animations::{Effect, EffectInstance, GraphicChartBuildType, Playback};
pub(super) use props::{KEYS, value};

#[cold]
fn unsupported(key: &str) -> Error {
    error(
        Code::UnsupportedProperty,
        "unsupported animation property, preset or target",
    )
    .with_property_wire(key.to_owned())
}

#[inline(never)]
pub(crate) fn kind(name: &str) -> bool {
    ["animation", "animate"]
        .iter()
        .any(|k| name.eq_ignore_ascii_case(k))
}

fn path(slide: usize, index: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("slide").with(Predicate::Index(Position::new(slide))),
        Step::new("animation").with(Predicate::Index(Position::new(index))),
    ])
}

#[inline(never)]
fn new_effect(id: u32, paragraph: Option<u32>, chart: Option<GraphicChartBuildType>) -> Playback {
    Playback {
        timing: EffectInstance::new(id, Effect::Fade).with_group_id(0u32),
        paragraph,
        motion_path: None,
        chart_build: chart,
    }
}

fn charge(props: &Props<'_>, limits: &SemanticLimits) -> Result<usize> {
    let bytes = props.iter().fold(0usize, |sum, (_, v)| {
        sum.saturating_add(v.as_text().map_or(size_of::<u32>(), str::len))
    });
    bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    Ok(bytes)
}

fn update(effects: &mut [Playback], index: usize, props: &Props<'_>) -> Result<()> {
    let effect = &mut effects[index];
    props::apply(effect, props)?;
    if let Some(mode) = effect.chart_build {
        let id = effect.timing.shape_id;
        for e in effects {
            if e.timing.shape_id == id {
                e.chart_build = Some(mode);
            }
        }
    }
    Ok(())
}

impl Pptx {
    #[inline(never)]
    fn publish_effects(
        &self,
        slide: usize,
        effects: &[Playback],
        limits: &SemanticLimits,
        props: Option<&Props<'_>>,
    ) -> Result<Commit> {
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let source = self.editable_owner_for_write()?;
        let base = self.eager_base(&source)?;
        let mut edit = base.edit_with_options(opened_edit_options(limits.max_snapshot_bytes()))?;
        edit.set_animations(slide, effects).map_err(|err| {
            if err.refusal().is_some()
                && let Some((k, _)) = props.and_then(|p| p.iter().next())
            {
                return error(
                    Code::UnsupportedProperty,
                    "the slide timing tree or presentation protection prevents this animation edit",
                )
                .with_property_wire(k.as_str().to_owned());
            }
            super::write::native_error(err)
        })?;
        self.commit_native(source, edit)
    }

    #[inline(never)]
    pub(super) fn add_animation(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "animations can only be appended",
            ));
        }
        let target = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let (tree, paragraph) = match target.item() {
            Item::Tree(t)
                if matches!(
                    t.kind,
                    Kind::Shape | Kind::Picture | Kind::Chart | Kind::Placeholder
                ) =>
            {
                (t, None)
            },
            Item::Paragraph(t) if t.shape.kind == Kind::Shape && t.cell.get().is_none() => {
                (&t.shape, Some(t.paragraph))
            },
            _ => {
                return Err(error(
                    Code::UnsupportedType,
                    "an animation needs a shape, picture, chart or shape paragraph",
                ));
            },
        };
        let slide = target
            .slide()
            .ok_or_else(|| error(Code::UnsupportedType, "an animation needs a slide object"))?;
        let id = tree
            .handle
            .view()
            .id()
            .ok_or_else(|| unsupported("effect"))?;
        charge(node.props(), limits)?;
        let mut effects = self.animation_effects(slide)?.to_vec();
        let index = effects.len();
        let chart = (tree.kind == Kind::Chart).then(|| {
            effects
                .iter()
                .find(|e| e.timing.shape_id == id)
                .and_then(|e| e.chart_build)
                .unwrap_or_default()
        });
        let mut effect = new_effect(id, paragraph, chart);
        effect.timing.order = index as u32 + 1;
        effects.push(effect);
        update(&mut effects, index, node.props())?;
        let commit = self.publish_effects(slide, &effects, limits, Some(node.props()))?;
        Ok((commit, path(slide, index)))
    }

    pub(super) fn edit_animation(
        &self,
        target: &TargetArg<'_>,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let path = target
            .path()
            .ok_or_else(|| error(Code::UnsupportedCapability, "select one animation by path"))?;
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Item::Animation(a) = node.item() else {
            return Err(error(Code::UnsupportedType, "expected an animation"));
        };
        let mut effects = a.effects.to_vec();
        if let Some(props) = props {
            charge(props, limits)?;
            update(&mut effects, a.effect, props)?;
        } else {
            effects.remove(a.effect);
            for (i, e) in effects.iter_mut().enumerate().skip(a.effect) {
                e.timing.order = i as u32 + 1;
            }
        }
        self.publish_effects(a.slide as usize, &effects, limits, props)
    }
}
