//! Explicit animation queries enumerate physical legacy, timing and
//! build-list records separately. A compatibility animation and its richer
//! replacement can coexist, so this inventory is not a playback order.
use super::{elements::Element, node::Node, spec::Kind};
use crate::{
    Result,
    node::{PathStep, Value},
};
use litchi_ppt::animation as ppt;
use std::borrow::Cow;

#[derive(Clone, Default)]
pub(crate) struct Animation {
    kind: &'static str,
    shape: Option<u32>,
    class: Option<&'static str>,
    preset: Option<i32>,
    order: Option<i16>,
    delay: Option<i32>,
    trigger: Option<&'static str>,
    effect: Option<&'static str>,
    build_id: Option<u32>,
}

impl Animation {
    pub(super) fn value(&self, key: &str) -> Option<Value<'static>> {
        Some(match key {
            "recordKind" => Value::Text(Cow::Borrowed(self.kind)),
            "shapeId" => Value::Int(i64::from(self.shape?)),
            "class" => Value::Text(Cow::Borrowed(self.class?)),
            "presetId" => Value::Int(i64::from(self.preset?)),
            "order" => Value::Int(i64::from(self.order?)),
            "delay" => Value::Int(i64::from(self.delay?)),
            "trigger" => Value::Text(Cow::Borrowed(self.trigger?)),
            "effect" => Value::Text(Cow::Borrowed(self.effect?)),
            "buildId" => Value::Int(i64::from(self.build_id?)),
            _ => return None,
        })
    }
}

fn legacy(effect: ppt::LegacyAnimationEffect) -> &'static str {
    use ppt::LegacyAnimationEffect::*;
    match effect {
        Cut => "cut",
        Random => "random",
        Blinds => "blinds",
        Checker => "checker",
        Cover => "cover",
        Dissolve => "dissolve",
        Fade => "fade",
        Pull => "pull",
        RandomBars => "randomBars",
        Strips => "strips",
        Wipe => "wipe",
        Zoom => "zoom",
        Fly => "fly",
        Split => "split",
        Flash => "flash",
        Diamond => "diamond",
        Plus => "plus",
        Wedge => "wedge",
        Wheel => "wheel",
        Circle => "circle",
    }
}

/// Only report a shape when the direct behavior children agree on it.
fn target(node: &ppt::ExtendedTimeNode) -> Option<u32> {
    use ppt::TimeNodeBehavior::*;
    let mut id = None;
    for child in &node.children {
        let behavior = match child.behavior.as_ref()? {
            Animate(b) => &b.behavior,
            Color(b) => &b.behavior,
            Effect(b) => &b.behavior,
            Motion(b) => &b.behavior,
            Rotation(b) => &b.behavior,
            Scale(b) => &b.behavior,
            Set(b) => &b.behavior,
            Command(b) => &b.behavior,
        };
        let ppt::TimeVisualElement::Shape { shape_id_ref, .. } = behavior.target else {
            return None;
        };
        if id
            .replace(shape_id_ref)
            .is_some_and(|old| old != shape_id_ref)
        {
            return None;
        }
    }
    id
}

pub(super) fn nodes<'f>(parent: &Node<'f>, slide: usize) -> Result<Vec<Node<'f>>> {
    use ppt::{
        BuildListEntry as Build, TimeEffectNodeType as Role, TimeEffectType as Class,
        TimeNodeProperty as Prop,
    };
    let Some(source) = parent.file().reader()?.slide_at(slide)? else {
        return Ok(Vec::new());
    };
    let mut output = Vec::new();
    let mut push = |animation| {
        output.push(Node::element_node(
            parent.file(),
            parent.steps(),
            PathStep::at(
                Kind::Animation.name(),
                litchi_core::Position::new(output.len()),
            ),
            Element::Animation { slide, animation },
        ));
    };
    for entry in source.animations()? {
        if let Some(atom) = &entry.animation.legacy_atom {
            push(Animation {
                kind: "legacy",
                shape: Some(entry.shape_id),
                order: Some(atom.order_id),
                delay: Some(atom.delay_time_ms),
                trigger: Some(if atom.automatic {
                    "automatic"
                } else {
                    "onClick"
                }),
                effect: Some(legacy(atom.effect)),
                ..Default::default()
            });
        }
    }
    if let Some(extension) = source.animation_extension()? {
        let mut pending = extension.time_node.iter().collect::<Vec<_>>();
        while let Some(node) = pending.pop() {
            pending.extend(node.children.iter().rev());
            let Some(properties) = &node.properties else {
                continue;
            };
            let mut effect = Animation {
                kind: "timeNode",
                ..Default::default()
            };
            for property in &properties.properties {
                match property {
                    Prop::EffectId(id) => effect.preset = Some(*id),
                    Prop::EffectType(class) => {
                        effect.class = Some(match class {
                            Class::Entrance => "entr",
                            Class::Exit => "exit",
                            Class::Emphasis => "emph",
                            Class::MotionPath => "path",
                            Class::ActionVerb => "verb",
                            Class::MediaCommand => "mediacall",
                        })
                    },
                    Prop::EffectNodeType(role) => {
                        effect.trigger = match role {
                            Role::ClickEffect => Some("onClick"),
                            Role::WithPrevious => Some("withPrevious"),
                            Role::AfterPrevious => Some("afterPrevious"),
                            _ => None,
                        }
                    },
                    Prop::GroupId(id) => effect.build_id = u32::try_from(*id).ok(),
                    _ => {},
                }
            }
            if effect.preset.is_some() {
                effect.shape = target(node);
                push(effect);
            }
        }
        if let Some(builds) = &extension.build_list {
            for build in &builds.builds {
                let (kind, atom) = match build {
                    Build::Paragraph(b) => ("paragraphBuild", &b.atom),
                    Build::Chart(b) => ("chartBuild", &b.atom),
                    Build::Diagram(b) => ("diagramBuild", &b.atom),
                };
                push(Animation {
                    kind,
                    shape: Some(atom.shape_id_ref),
                    build_id: Some(atom.build_id),
                    ..Default::default()
                });
            }
        }
    }
    Ok(output)
}
