//! Resolve effect addresses against the current slide and publish one native edit.
mod batch;
pub(in crate::format::pptx) use batch::candidate;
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
        paragraph_end: paragraph,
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

fn append_at(effects: &[Playback]) -> usize {
    effects
        .iter()
        .rposition(|p| p.timing.sequence_context == litchi_pptx::animations::SequenceContext::Main)
        .map_or(effects.len(), |i| i + 1)
}

fn target_effect(tree: &super::node::TreeItem, paragraph: Option<u32>) -> Result<Playback> {
    let id = tree
        .handle
        .view()
        .id()
        .ok_or_else(|| unsupported("effect"))?;
    let mut p = new_effect(
        id,
        paragraph,
        (tree.kind == Kind::Chart).then_some(GraphicChartBuildType::AllAtOnce),
    );
    p.timing.order = 0;
    if tree.kind == Kind::Picture {
        p.timing.group_id = None;
    }
    Ok(p)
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
            if let Some(refusal) = err.refusal()
                && let Some(props) = props
                && let Some((k, _)) = props
                    .iter()
                    .find(|(k, _)| {
                        let op = refusal.operation();
                        k.eq_ignore_ascii_case(op)
                            || (op == "duration" && k.eq_ignore_ascii_case("dur"))
                            || (op == "effect"
                                && ["class", "presetId", "direction", "path", "motionPath", "d"]
                                    .iter()
                                    .any(|v| k.eq_ignore_ascii_case(v)))
                    })
                    .or_else(|| props.iter().next())
            {
                return error(Code::UnsupportedProperty, refusal.reason())
                    .with_property_wire(k.as_str().to_owned());
            }
            super::write::native_error(err)
        })?;
        self.commit_native(source, edit)
    }

    /// Assign to any element, an effect and the short form of a shape included.
    pub(super) fn set_any(
        &self,
        target: TargetArg<'_>,
        props: Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        match super::write::request::target_kind(&target).unwrap_or(Kind::Shape) {
            Kind::Animation => self.edit_animation(&target, Some(&props), limits),
            Kind::Shape
                if props
                    .iter()
                    .any(|(k, _)| k.eq_ignore_ascii_case("animation")) =>
            {
                self.set_short_animation(target, props, limits)
            },
            _ => self.set_inner(target, props, limits),
        }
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
        let (slide, effect) = self.new_effect_on(&parent, node.props(), limits)?;
        let mut effects = self.animation_effects(slide)?.to_vec();
        let index = append_at(&effects);
        effects.push(effect);
        let commit = self.publish_effects(slide, &effects, limits, Some(node.props()))?;
        Ok((commit, path(slide, index)))
    }

    /// The slide of an animated object and the effect the assignments describe.
    fn new_effect_on(
        &self,
        parent: &PathArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(usize, Playback)> {
        let target = crate::path::resolve::get(&Nav::new(self), parent)?;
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
        charge(props, limits)?;
        let mut effect = target_effect(tree, paragraph)?;
        props::apply(&mut effect, props)?;
        Ok((slide, effect))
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
            props::apply(&mut effects[a.effect], props)?;
        } else {
            effects.remove(a.effect);
        }
        self.publish_effects(a.slide as usize, &effects, limits, props)
    }
}
