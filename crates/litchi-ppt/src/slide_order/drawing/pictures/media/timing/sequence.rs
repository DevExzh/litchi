//! The two events PowerPoint uses to start a clip. A slide starts its
//! main sequence on entry. Clicking a poster runs an interactive sequence.
use crate::animation::{
    ExtendedTimeNode as Node, TimeBehavior, TimeBehaviorAtom, TimeCommandBehavior,
    TimeCommandBehaviorAtom, TimeCommandBehaviorType, TimeCondition, TimeConditionAtom,
    TimeConditionType as When, TimeEffectNodeType as Effect, TimeEffectType, TimeNodeBehavior,
    TimeNodeFill as Fill, TimeNodeKind as Kind, TimeNodeProperty as Property, TimeNodePropertyList,
    TimeNodeRestart as Restart, TimeSequenceData, TimeSequenceNextAction,
    TimeTriggerEvent as Event, TimeTriggerObject as Trigger, TimeVisualElement as Target,
};

fn condition(when: When, event: Event, visual: Option<Target>) -> TimeCondition {
    let trigger = match event {
        Event::OnBegin => Trigger::TimeNode,
        Event::TimeNodeEnd => Trigger::RuntimeNodeReference,
        Event::None => Trigger::None,
        _ => Trigger::VisualElement,
    };
    TimeCondition {
        condition_type: when,
        atom: TimeConditionAtom {
            trigger_object: trigger,
            trigger_event: event,
            target_id: if visual.is_none() && event != Event::None {
                2
            } else {
                0
            },
            delay_ms: 0,
        },
        visual_target: visual,
    }
}

fn node(properties: Vec<Property>) -> Node {
    Node {
        properties: Some(TimeNodePropertyList { properties }),
        ..Node::default()
    }
}

pub(super) fn root() -> Node {
    let mut root = node(vec![Property::EffectNodeType(Effect::TimingRoot)]);
    root.atom.restart = Some(Restart::NeverLegacy);
    root.atom.duration_ms = Some(-1);
    root
}

pub(super) fn track(target: Target) -> Node {
    let mut media = node(vec![Property::DisplayHidden(true)]);
    media.atom.node_type = Some(Kind::Media);
    media.atom.fill = Some(Fill::ResetWhenInactive);
    media.visual_target = Some(target);
    media.begin_conditions.push(delay(-1));
    media
}

fn delay(ms: i32) -> TimeCondition {
    let mut start = condition(When::Begin, Event::None, None);
    start.atom.delay_ms = ms;
    start
}

pub(super) fn start(target: Target, automatic: bool) -> Node {
    let hold = Some(Fill::HoldUntilParentEndsLegacy);
    let mut child = node(vec![]);
    child.atom.node_type = Some(Kind::Behavior);
    child.atom.fill = hold;
    child.atom.duration_ms = Some(1);
    child.behavior = Some(TimeNodeBehavior::Command(TimeCommandBehavior {
        atom: TimeCommandBehaviorAtom {
            command_type: Some(TimeCommandBehaviorType::Call),
            command_used: true,
        },
        command: Some(
            if automatic {
                "playFrom(0.0)"
            } else {
                "togglePause"
            }
            .into(),
        ),
        behavior: TimeBehavior {
            atom: TimeBehaviorAtom {
                additive: None,
                attribute_names_used: false,
            },
            target: target.clone(),
            attribute_names: None,
            properties: Some(crate::animation::TimeBehaviorPropertyList { properties: vec![] }),
        },
    }));
    let effect = if automatic {
        Effect::AfterPrevious
    } else {
        Effect::ClickEffect
    };
    let props = vec![
        Property::EffectId(if automatic { 1 } else { 2 }),
        Property::EffectType(TimeEffectType::MediaCommand),
        Property::EffectDirection(0),
        Property::EffectNodeType(effect),
    ];
    for properties in [props, vec![], vec![]] {
        let mut group = node(properties);
        group.atom.fill = hold;
        group.begin_conditions.push(delay(0));
        group.children.push(child);
        child = group;
    }
    let mut seq;
    if automatic {
        seq = node(vec![Property::EffectNodeType(Effect::MainSequence)]);
        seq.atom.duration_ms = Some(-1);
        seq.begin_conditions
            .push(condition(When::Next, Event::OnNext, Some(Target::Page)));
        seq.end_conditions.push(condition(
            When::Previous,
            Event::OnPrevious,
            Some(Target::Page),
        ));
        child.begin_conditions = vec![delay(-1), condition(When::Begin, Event::OnBegin, None)];
    } else {
        seq = node(vec![
            Property::EventFilter("cancelBubble".into()),
            Property::EffectNodeType(Effect::InteractiveSequence),
        ]);
        seq.atom.restart = Some(Restart::WhenNotActive);
        seq.atom.fill = hold;
        for when in [When::Next, When::Begin] {
            seq.begin_conditions
                .push(condition(when, Event::MouseClick, Some(target.clone())));
        }
        seq.end_sync_condition = Some(condition(When::EndSync, Event::TimeNodeEnd, None));
    }
    seq.atom.node_type = Some(Kind::Sequential);
    seq.sequence_data = Some(TimeSequenceData {
        concurrent: Some(true),
        next_action: Some(TimeSequenceNextAction::SeekToNaturalEnd),
        previous_action: None,
    });
    seq.children.push(child);
    seq
}
