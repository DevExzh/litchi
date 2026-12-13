//! Maps shape effects onto the slide's native timing tree and legacy build atoms.

use std::collections::{HashMap, HashSet};

use litchi_ppt::animation as ppt;
use litchi_ppt::writer::Builder;
use litchi_pptx::animations::{
    Direction, Duration, EffectInstance, Sequence, SequenceContext, Trigger,
};

use super::ppt_write::write_error;
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

fn node(kind: ppt::TimeNodeKind, role: ppt::TimeEffectNodeType) -> ppt::ExtendedTimeNode {
    ppt::ExtendedTimeNode {
        atom: ppt::TimeNodeAtom {
            node_type: Some(kind),
            fill: Some(ppt::TimeNodeFill::HoldUntilParentEnds),
            ..Default::default()
        },
        properties: Some(ppt::TimeNodePropertyList {
            properties: vec![ppt::TimeNodeProperty::EffectNodeType(role)],
        }),
        ..Default::default()
    }
}

fn condition(
    kind: ppt::TimeConditionType,
    event: ppt::TimeTriggerEvent,
    delay_ms: i32,
) -> ppt::TimeCondition {
    let page = matches!(
        kind,
        ppt::TimeConditionType::Previous | ppt::TimeConditionType::Next
    );
    ppt::TimeCondition {
        condition_type: kind,
        atom: ppt::TimeConditionAtom {
            trigger_object: if page {
                ppt::TimeTriggerObject::VisualElement
            } else {
                ppt::TimeTriggerObject::None
            },
            trigger_event: event,
            target_id: 0,
            delay_ms,
        },
        visual_target: page.then_some(ppt::TimeVisualElement::Page),
    }
}

fn behavior(target: u32, attribute: Option<&str>) -> ppt::TimeBehavior {
    ppt::TimeBehavior {
        atom: ppt::TimeBehaviorAtom {
            additive: None,
            attribute_names_used: attribute.is_some(),
        },
        attribute_names: attribute.map(|name| vec![name.to_owned()]),
        properties: None,
        target: ppt::TimeVisualElement::Shape {
            kind: ppt::TimeVisualElementKind::Shape,
            shape_id_ref: target,
            data1: 0,
            data2: 0,
        },
    }
}

fn visibility(target: u32, visible: bool) -> ppt::TimeNodeBehavior {
    ppt::TimeNodeBehavior::Set(ppt::TimeSetBehavior {
        atom: ppt::TimeSetBehaviorAtom {
            to_used: true,
            value_type: Some(ppt::TimeAnimateValueType::Number),
        },
        to: Some(if visible { "visible" } else { "hidden" }.into()),
        behavior: behavior(target, Some("style.visibility")),
    })
}

fn leaf(value: ppt::TimeNodeBehavior, duration_ms: i32) -> ppt::ExtendedTimeNode {
    ppt::ExtendedTimeNode {
        atom: ppt::TimeNodeAtom {
            node_type: Some(ppt::TimeNodeKind::Behavior),
            duration_ms: Some(duration_ms),
            fill: Some(ppt::TimeNodeFill::HoldUntilParentEnds),
            ..Default::default()
        },
        behavior: Some(value),
        ..Default::default()
    }
}

/// The PowerPoint 97 fallback for a shape's first entrance effect.
fn legacy(animation: &EffectInstance) -> Option<ppt::AnimationInfo> {
    use ppt::LegacyAnimationEffect as E;
    if animation.effect.preset_class() != "entr" {
        return None;
    }
    let (effect, direction) = match animation.effect.preset_id() {
        1 => (E::Cut, 0),
        10 => (E::Fade, 0),
        22 => (
            E::Wipe,
            match animation.direction {
                Some(Direction::Down) => 1,
                Some(Direction::Left) => 2,
                Some(Direction::Up) => 3,
                _ => 0,
            },
        ),
        _ => return None,
    };
    let mut info = ppt::AnimationInfo::new();
    info.legacy_atom = Some(ppt::LegacyAnimationAtom {
        build_type: ppt::LegacyAnimationBuild::OneBuild,
        effect,
        effect_direction: direction,
        automatic: animation.trigger != Trigger::OnClick,
        play: true,
        delay_time_ms: i32::try_from(animation.delay).unwrap_or(i32::MAX),
        order_id: i16::try_from(animation.order).unwrap_or(i16::MAX),
        ..Default::default()
    });
    Some(info)
}

fn position(target: u32, axis: &str, outside: &str, entrance: bool) -> ppt::TimeNodeBehavior {
    let original = if axis == "ppt_x" { "#ppt_x" } else { "#ppt_y" };
    let (start, end) = if entrance {
        (outside, original)
    } else {
        (original, outside)
    };
    let entries = [(0, start), (1000, end)].map(|(time, v)| ppt::TimeAnimationValue {
        time,
        value: Some(ppt::TimeVariantValue::String(v.into())),
        formula: None,
    });
    ppt::TimeNodeBehavior::Animate(ppt::TimeAnimateBehavior {
        atom: ppt::TimeAnimateBehaviorAtom {
            calculation_mode: Some(ppt::TimeAnimateCalculationMode::Linear),
            by_used: false,
            from_used: false,
            to_used: false,
            animation_values_used: true,
            value_type: Some(ppt::TimeAnimateValueType::Number),
        },
        values: Some(ppt::TimeAnimationValueList {
            entries: Vec::from(entries),
        }),
        by: None,
        from: None,
        to: None,
        behavior: behavior(target, Some(axis)),
    })
}

fn effect(animation: &EffectInstance, target: u32) -> Option<ppt::ExtendedTimeNode> {
    use ppt::{
        TimeEffectFilter as F, TimeEffectType as T, TimeNodeBehavior as B, TimeNodeProperty as P,
    };
    let class = match animation.effect.preset_class() {
        "entr" => T::Entrance,
        "exit" => T::Exit,
        "emph" => T::Emphasis,
        _ => return None,
    };
    let id = animation.effect.preset_id();
    let entrance = class == T::Entrance;
    let role = match animation.trigger {
        Trigger::OnClick => ppt::TimeEffectNodeType::ClickEffect,
        Trigger::WithPrevious => ppt::TimeEffectNodeType::WithPrevious,
        Trigger::AfterPrevious => ppt::TimeEffectNodeType::AfterPrevious,
    };
    let mut group = node(ppt::TimeNodeKind::Parallel, role);
    let properties = &mut group.properties.as_mut()?.properties;
    properties.extend([P::EffectId(i32::try_from(id).ok()?), P::EffectType(class)]);
    let duration = match animation.duration {
        Duration::Finite(ms) => i32::try_from(ms).unwrap_or(i32::MAX),
        Duration::Indefinite => -1,
    };
    let value = match (class, id) {
        (T::Entrance | T::Exit, 1) => visibility(target, entrance),
        (T::Entrance | T::Exit, 2) => {
            use Direction::{Down, DownLeft, DownRight, Left, Right, Up, UpLeft, UpRight};
            let x = match animation.direction {
                Some(Left | UpLeft | DownLeft) => "-#ppt_w/2",
                Some(Right | UpRight | DownRight) => "1+#ppt_w/2",
                _ => "#ppt_x",
            };
            let y = match animation.direction {
                Some(Up | UpLeft | UpRight) => "-#ppt_h/2",
                Some(Down | DownLeft | DownRight) | None => "1+#ppt_h/2",
                _ => "#ppt_y",
            };
            if entrance {
                group.children.push(leaf(visibility(target, true), 1));
            }
            group
                .children
                .push(leaf(position(target, "ppt_x", x, entrance), duration));
            position(target, "ppt_y", y, entrance)
        },
        (T::Entrance | T::Exit, 9 | 10 | 22) => {
            let filter = match id {
                9 => F::Dissolve,
                10 => F::Fade,
                _ => match animation.direction {
                    Some(Direction::Up) => F::WipeUp,
                    Some(Direction::Left) => F::WipeLeft,
                    Some(Direction::Down) => F::WipeDown,
                    _ => F::WipeRight,
                },
            };
            if entrance {
                group.children.push(leaf(visibility(target, true), 1));
            }
            B::Effect(ppt::TimeEffectBehavior {
                atom: ppt::TimeEffectBehaviorAtom {
                    transition: Some(if entrance {
                        ppt::TimeEffectTransition::In
                    } else {
                        ppt::TimeEffectTransition::Out
                    }),
                    filter_used: true,
                    progress_used: false,
                    runtime_context_used: false,
                },
                filter: Some(filter),
                progress: None,
                runtime_context: None,
                behavior: behavior(target, None),
            })
        },
        (T::Emphasis, 8) => B::Rotation(ppt::TimeRotationBehavior {
            atom: ppt::TimeRotationBehaviorAtom {
                by_degrees: Some(360.0),
                from_degrees: None,
                to_degrees: None,
                direction: None,
            },
            behavior: behavior(target, Some("r")),
        }),
        (T::Emphasis, 6) => B::Scale(ppt::TimeScaleBehavior {
            atom: ppt::TimeScaleBehaviorAtom {
                by_percent: Some((150.0, 150.0)),
                from_percent: None,
                to_percent: None,
                zoom_contents: None,
            },
            behavior: behavior(target, None),
        }),
        _ => return None,
    };
    group.children.push(leaf(value, duration));
    if let Some(id) = animation
        .group_id
        .and_then(|g| i32::try_from(g.value()).ok())
    {
        properties.push(P::GroupId(id));
    }
    if animation.auto_reverse {
        group.modifiers.push(ppt::TimeModifier::AutomaticReverse(1));
    }

    group.begin_conditions.push(condition(
        ppt::TimeConditionType::Begin,
        ppt::TimeTriggerEvent::None,
        i32::try_from(animation.delay).unwrap_or(i32::MAX),
    ));
    Some(group)
}

fn main_sequence() -> ppt::ExtendedTimeNode {
    use ppt::{
        TimeConditionType as C, TimeEffectNodeType as R, TimeNodeKind as N, TimeTriggerEvent as E,
    };
    let mut main = node(N::Sequential, R::MainSequence);
    main.atom.duration_ms = Some(-1);
    main.sequence_data = Some(ppt::TimeSequenceData {
        concurrent: Some(true),
        next_action: Some(ppt::TimeSequenceNextAction::SeekToNaturalEnd),
        previous_action: None,
    });
    main.begin_conditions.push(condition(C::Next, E::OnNext, 0));
    main.end_conditions
        .push(condition(C::Previous, E::OnPrevious, 0));
    main
}

/// Recognize only complete main sequences of independent, click-triggered
/// effects. A partial translation could hide a shape permanently or change
/// the click order, so any unsupported group retains the legacy route.
pub(super) fn read_clicks(
    root: &ppt::ExtendedTimeNode,
    shapes: &[super::model::Shape],
    legacy_shapes: &[ppt::ShapeAnimation],
) -> Option<Sequence> {
    use litchi_pptx::animations::{Effect, Limits};
    use ppt::{
        TimeConditionType as C, TimeEffectNodeType as R, TimeEffectType as T,
        TimeNodeBehavior as B, TimeNodeKind as N, TimeNodeProperty as P, TimeTriggerEvent as E,
    };
    use std::fmt::Write as _;

    let [main] = root.children.as_slice() else {
        return None;
    };
    let limits = Limits::DEFAULT;
    if main.children.is_empty() || main.children.len() > limits.max_input_bytes / 2048 {
        return None;
    }
    let mut expected_root = node(N::Parallel, R::TimingRoot);
    expected_root.atom.duration_ms = Some(-1);
    expected_root.atom.restart = Some(ppt::TimeNodeRestart::Never);
    let mut expected_main = main_sequence();
    let mut ids = HashSet::new();
    let mut xml = String::from(
        r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>"#,
    );
    for (i, click) in main.children.iter().enumerate() {
        let [group] = click.children.as_slice() else {
            return None;
        };
        let [action] = group.children.as_slice() else {
            return None;
        };
        let [
            P::EffectNodeType(R::ClickEffect),
            P::EffectId(id),
            P::EffectType(class),
        ] = action.properties.as_ref()?.properties.as_slice()
        else {
            return None;
        };
        let entrance = match class {
            T::Entrance => true,
            T::Exit => false,
            _ => return None,
        };
        let leaf = action.children.last()?;
        let duration = u32::try_from(leaf.atom.duration_ms?)
            .ok()
            .filter(|&v| v > 0)?;
        let delay = u32::try_from(group.begin_conditions.first()?.atom.delay_ms).ok()?;
        let mut direction = None;
        let mut subtype = 0;
        let (target, filter) = match (id, leaf.behavior.as_ref()?) {
            (1, B::Set(b)) => (&b.behavior.target, None),
            (10, B::Effect(b)) => (&b.behavior.target, Some("fade")),
            (9, B::Effect(b)) => (&b.behavior.target, Some("dissolve")),
            (22, B::Effect(b)) => {
                use ppt::TimeEffectFilter as F;
                let (dir, code, filter) = match b.filter.as_ref()? {
                    F::WipeUp => (Direction::Up, 1, "wipe(up)"),
                    F::WipeRight => (Direction::Right, 2, "wipe(right)"),
                    F::WipeDown => (Direction::Down, 4, "wipe(down)"),
                    F::WipeLeft => (Direction::Left, 8, "wipe(left)"),
                    _ => return None,
                };
                direction = Some(dir);
                subtype = code;
                (&b.behavior.target, Some(filter))
            },
            _ => return None,
        };
        let ppt::TimeVisualElement::Shape {
            shape_id_ref: target,
            ..
        } = *target
        else {
            return None;
        };
        let class = if entrance { "entr" } else { "exit" };
        let mut animation = EffectInstance::new(target, Effect::Custom(format!("{class}:{id}")))
            .with_duration_ms(duration);
        animation.direction = direction;
        let mut wrapper = node(N::Parallel, R::ClickParallel);
        wrapper
            .begin_conditions
            .push(condition(C::Begin, E::None, -1));
        let mut expected = node(N::Parallel, R::AfterGroup);
        expected
            .begin_conditions
            .push(condition(C::Begin, E::None, delay as i32));
        expected.children.push(effect(&animation, target)?);
        wrapper.children.push(expected);
        expected_main.children.push(wrapper);
        ids.insert(target);

        // Keep explicit behavior leaves. A preset label alone does not
        // play a filter or hide the target on exit.
        let base = 3 + i * 5;
        let (group_id, effect_id, set_id, filter_id) = (base + 1, base + 2, base + 3, base + 4);
        write!(xml,r#"<p:par><p:cTn id="{base}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{group_id}" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{effect_id}" presetID="{id}" presetClass="{class}" presetSubtype="{subtype}" fill="hold" nodeType="clickEffect" dur="{duration}"><p:childTnLst>"#).ok()?;
        if entrance || filter.is_none() {
            let state = if entrance { "visible" } else { "hidden" };
            // A filter starts with a one-millisecond visibility setter.
            // For appear and disappear this is the entire effect.
            let set_ms = if filter.is_none() { duration } else { 1 };
            write!(xml,r#"<p:set><p:cBhvr><p:cTn id="{set_id}" dur="{set_ms}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="{state}"/></p:to></p:set>"#).ok()?;
        }
        if let Some(filter) = filter {
            let transition = if entrance { "in" } else { "out" };
            write!(xml,r#"<p:animEffect transition="{transition}" filter="{filter}"><p:cBhvr><p:cTn id="{filter_id}" dur="{duration}" fill="hold"/><p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl></p:cBhvr></p:animEffect>"#).ok()?;
        }
        xml.push_str("</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>");
    }
    expected_root.children.push(expected_main);
    if &expected_root != root || legacy_shapes.iter().any(|s| !ids.contains(&s.shape_id)) {
        return None;
    }
    // A target must survive conversion exactly once, at slide scope.
    let mut found = HashSet::new();
    for shape in shapes {
        if ids.contains(&shape.id) && !found.insert(shape.id) {
            return None;
        }
        if matches!(shape.kind, super::model::ShapeKind::Group { .. }) {
            return None;
        }
    }
    if found != ids {
        return None;
    }
    xml.push_str(r#"</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"#);
    let sequence = Sequence::parse_timing_xml(&xml, limits).ok()?;
    (sequence.len() == main.children.len()).then_some(sequence)
}

#[derive(Clone, Copy)]
pub(super) struct Target {
    pub location: Location,
    pub shape_index: Option<usize>,
}

pub(super) fn index_target(
    targets: &mut HashMap<u32, Target>,
    shape: &super::model::Shape,
    target: Target,
) {
    targets.insert(shape.id, target);
    if let super::model::ShapeKind::Group { children, .. } = &shape.kind {
        for child in children {
            index_target(
                targets,
                child,
                Target {
                    shape_index: None,
                    ..target
                },
            );
        }
    }
}

pub(super) fn write(
    builder: &mut Builder,
    slide: usize,
    sequence: &Sequence,
    targets: &HashMap<u32, Target>,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    use ppt::{
        TimeConditionType as C, TimeEffectNodeType as R, TimeNodeKind as N, TimeTriggerEvent as E,
    };
    let target_for = |id: &u32| {
        targets.get(id).copied().unwrap_or(Target {
            location: Location::Slide { slide },
            shape_index: None,
        })
    };
    let mut main = main_sequence();
    let mut legacy_targets = HashSet::new();
    // Group starts and ends are relative to the most recent click. None
    // denotes an indefinite end that an automatic successor cannot pass.
    let mut group_start = Some(0_i32);
    let mut click_end = Some(0_i32);
    for animation in &sequence.animations {
        let Target {
            location,
            shape_index,
        } = target_for(&animation.shape_id);
        let Some(index) = shape_index else {
            recorder.dropped(Category::Animations, location, Reason::NotRepresentable)?;
            continue;
        };
        let id = builder.slide_shape_id(slide, index).map_err(write_error)?;
        let Some(mut effect) =
            effect(animation, id).filter(|_| animation.sequence_context == SequenceContext::Main)
        else {
            recorder.dropped(Category::Animations, location, Reason::NotYetSupported)?;
            continue;
        };
        if legacy_targets.insert(index)
            && let Some(info) = legacy(animation)
        {
            builder
                .set_shape_animation(slide, index, info)
                .map_err(write_error)?;
        }
        let new_click = animation.trigger == Trigger::OnClick || main.children.is_empty();
        if new_click {
            click_end = Some(0);
            let mut click = node(N::Parallel, R::ClickParallel);
            click.begin_conditions.push(condition(
                C::Begin,
                E::None,
                if animation.trigger == Trigger::OnClick {
                    -1
                } else {
                    0
                },
            ));
            main.children.push(click);
        }
        let click = main.children.last_mut().expect("click group was added");
        let delay = i32::try_from(animation.delay).unwrap_or(i32::MAX);
        let relative_delay = if animation.trigger != Trigger::WithPrevious || new_click {
            group_start = click_end.map(|end| end.saturating_add(delay));
            let mut group = node(N::Parallel, R::AfterGroup);
            group
                .begin_conditions
                .push(condition(C::Begin, E::None, group_start.unwrap_or(-1)));
            click.children.push(group);
            effect.begin_conditions[0].atom.delay_ms = 0;
            0
        } else {
            delay
        };
        click_end = match (click_end, group_start, animation.duration) {
            (Some(end), Some(start), Duration::Finite(ms)) => {
                let duration = i32::try_from(ms)
                    .unwrap_or(i32::MAX)
                    .saturating_mul(if animation.auto_reverse { 2 } else { 1 });
                Some(
                    end.max(
                        start
                            .saturating_add(relative_delay)
                            .saturating_add(duration),
                    ),
                )
            },
            _ => None,
        };
        click
            .children
            .last_mut()
            .expect("effect group was added")
            .children
            .push(effect);
        recorder.converted(Category::Animations, 1);
        if animation.effect.preset_class() == "emph"
            || animation.auto_reverse
            || animation.repeat.is_some()
            || animation.speed.is_some()
            || animation.time_filter.is_some()
        {
            recorder.degraded(Category::Animations, location, Reason::Approximated)?;
        }
    }
    if !main.children.is_empty() {
        let mut root = node(N::Parallel, R::TimingRoot);
        root.atom.duration_ms = Some(-1);
        root.atom.restart = Some(ppt::TimeNodeRestart::Never);
        root.children.push(main);
        builder
            .set_animation_tree(slide, &root)
            .map_err(write_error)?;
    }
    let mut builds = ppt::BuildList::new();
    for build in &sequence.paragraph_builds {
        use litchi_pptx::animations::ParagraphBuildType as X;
        let Target {
            location,
            shape_index,
        } = target_for(&build.shape_id);
        let Some(index) = shape_index else {
            recorder.dropped(Category::Animations, location, Reason::NotRepresentable)?;
            continue;
        };
        let (automatic, delay) = match build.auto_advance {
            Duration::Finite(ms) => (true, ms),
            Duration::Indefinite => (false, 0),
        };
        if !build.templates.is_empty() {
            recorder.degraded(Category::Animations, location, Reason::Approximated)?;
        }
        builds.add_build(ppt::BuildListEntry::Paragraph(ppt::ParagraphBuild {
            atom: ppt::BuildAtom {
                build_id: build.group_id.value(),
                shape_id_ref: builder.slide_shape_id(slide, index).map_err(write_error)?,
                expanded: true,
                ui_expanded: build.ui_expand,
            },
            paragraph: ppt::ParagraphBuildAtom {
                build_type: match build.build_type {
                    X::AllAtOnce => ppt::ParagraphBuildType::AllAtOnce,
                    X::Whole => ppt::ParagraphBuildType::AsAWhole,
                    X::Paragraph => ppt::ParagraphBuildType::BuildByNthLevel,
                    X::Custom => ppt::ParagraphBuildType::CustomBuild,
                },
                build_level: build.build_level,
                animate_background: build.animate_background,
                reverse: build.reverse,
                user_set_animate_background: !build.auto_update_animate_background,
                automatic,
                delay_time_ms: delay,
            },
            levels: Vec::new(),
        }));
    }
    if !builds.builds.is_empty() {
        builder
            .set_animation_builds(slide, &builds)
            .map_err(write_error)?;
    }
    for id in sequence
        .diagram_builds
        .iter()
        .map(|b| b.shape_id)
        .chain(sequence.graphic_builds.iter().map(|b| b.shape_id))
        .chain(sequence.ole_chart_builds.iter().map(|b| b.shape_id))
    {
        recorder.degraded(
            Category::Animations,
            target_for(&id).location,
            Reason::Approximated,
        )?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use ppt::TimeNodeKind;

    #[test]
    fn omitted_and_unsupported_targets_name_their_source_shapes() {
        let mut builder = Builder::new();
        let slide = builder.add_slide().unwrap();
        builder.add_textbox(slide, 0, 0, 100, 30, "target").unwrap();
        let location = |index| Location::Shape {
            container: crate::report::ShapeContainer::Slide(slide),
            index,
        };
        let targets = HashMap::from([
            (
                20,
                Target {
                    location: location(3),
                    shape_index: None,
                },
            ),
            (
                30,
                Target {
                    location: location(7),
                    shape_index: Some(0),
                },
            ),
        ]);
        let mut sequence = Sequence::new();
        for id in [20, 30] {
            sequence.add(EffectInstance::new(
                id,
                litchi_pptx::animations::Effect::Custom("path:2".into()),
            ));
        }
        let options = crate::Options::new();
        let mut recorder = Recorder::new(&options);
        write(&mut builder, slide, &sequence, &targets, &mut recorder).unwrap();
        let report = recorder.finish(()).report;
        assert_eq!(
            report
                .findings_in(Category::Animations)
                .map(|f| f.location)
                .collect::<Vec<_>>(),
            [location(3), location(7)]
        );
    }

    #[test]
    fn click_groups_are_parallel_and_overlapping_effects_delay_the_next_group() {
        let mut builder = Builder::new();
        let slide = builder.add_slide().unwrap();
        builder.add_textbox(slide, 0, 0, 100, 30, "target").unwrap();
        let mut seq = Sequence::new();
        for (trigger, duration, delay) in [
            (Trigger::OnClick, 400, 50),
            (Trigger::WithPrevious, 800, 100),
            (Trigger::AfterPrevious, 120, 75),
            (Trigger::OnClick, 50, 30),
        ] {
            let mut effect = EffectInstance::new(6, litchi_pptx::animations::Effect::Fade);
            effect.trigger = trigger;
            effect.duration = Duration::Finite(duration);
            effect.delay = delay;
            seq.add(effect);
        }
        write(
            &mut builder,
            slide,
            &seq,
            &HashMap::from([(
                6,
                Target {
                    location: Location::Shape {
                        container: crate::report::ShapeContainer::Slide(0),
                        index: 0,
                    },
                    shape_index: Some(0),
                },
            )]),
            &mut Recorder::new(&crate::Options::new()),
        )
        .unwrap();
        let converted = builder.build().unwrap();
        let producer = litchi_ppt::Package::from_bytes(include_bytes!(
            "../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
        ))
        .unwrap();
        for (package, index) in [(&producer, 1), (&converted, 0)] {
            let presentation = package.presentation().unwrap();
            let slide = presentation.slide_at(index).unwrap().unwrap();
            let root = slide
                .animation_extension()
                .unwrap()
                .unwrap()
                .time_node
                .as_ref()
                .unwrap();
            let main = &root.children[0];
            assert_eq!(main.atom.node_type, Some(TimeNodeKind::Sequential));
            for click in &main.children {
                assert_eq!(
                    click.atom.node_type.unwrap_or(TimeNodeKind::Parallel),
                    TimeNodeKind::Parallel
                );
                assert_eq!(click.begin_conditions[0].atom.delay_ms, -1);
                for group in &click.children {
                    assert_eq!(
                        group.atom.node_type.unwrap_or(TimeNodeKind::Parallel),
                        TimeNodeKind::Parallel
                    );
                    assert!(!group.begin_conditions.is_empty());
                }
            }
            if index == 0 {
                assert_eq!(main.children.len(), 2);
                let groups = &main.children[0].children;
                assert_eq!(groups[0].begin_conditions[0].atom.delay_ms, 50);
                assert_eq!(groups[0].children[1].begin_conditions[0].atom.delay_ms, 100);
                assert_eq!(groups[1].begin_conditions[0].atom.delay_ms, 1025);
                assert_eq!(
                    main.children[1].children[0].begin_conditions[0]
                        .atom
                        .delay_ms,
                    30
                );
            }
        }
    }
}
