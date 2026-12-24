//! A shape's short form edits its first whole-shape effect, creating it if absent.
use super::super::write::Proof;
use super::*;
use crate::Key;

fn parse(s: &str) -> Props<'_> {
    let mut tokens = s.split('-');
    let effect = tokens.next().unwrap_or_default();
    let mut props = Props::new().with(
        Key::wire("effect"),
        if effect.eq_ignore_ascii_case("fadeIn") {
            "fade"
        } else {
            effect
        },
    );
    for token in tokens {
        let (k, v) = match token {
            "with" => ("trigger", "withPrevious"),
            "after" => ("trigger", "afterPrevious"),
            "click" => ("trigger", "onClick"),
            "entrance" | "exit" | "emphasis" => ("class", token),
            _ if token.starts_with("delay=") => ("delay", &token[6..]),
            _ if token.parse::<u32>().is_ok() => ("duration", token),
            _ => ("direction", token),
        };
        props.push(Key::wire(k), v);
    }
    props
}

impl Pptx {
    #[inline(never)]
    pub(in crate::format::pptx) fn set_short_animation(
        &self,
        target: TargetArg<'_>,
        props: Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut animation = None;
        let mut rest = Props::new();
        for (k, v) in props.iter() {
            if k.eq_ignore_ascii_case("animation") {
                if animation.replace((k, v)).is_some() {
                    return Err(error(Code::InvalidArgument, "animation assigned twice"));
                }
            } else {
                rest.push(k.reborrow(), v.reborrow());
            }
        }
        let (key, v) = animation.expect("animation assignment");
        let key = key.as_str();
        let path = target.path().ok_or_else(|| unsupported(key))?;
        let shape = crate::path::resolve::get(&Nav::new(self), path)?;
        let slide = shape.slide().ok_or_else(|| unsupported(key))?;
        let id = shape
            .shape()
            .and_then(|t| t.view().id())
            .ok_or_else(|| unsupported(key))?;
        charge(&props, limits)?;
        let mut effects = self.animation_effects(slide)?.to_vec();
        let index = effects
            .iter()
            .position(|p| p.timing.shape_id == id && p.paragraph.is_none())
            .unwrap_or(effects.len());
        if index == effects.len() {
            let mut p = new_effect(id, None, None);
            p.timing.order = index as u32 + 1;
            p.timing.duration = 400u32.into();
            effects.push(p);
        }
        let values = parse(v.as_text().ok_or_else(|| unsupported(key))?);
        update(&mut effects, index, &values).map_err(|e| e.with_property_wire(key.to_owned()))?;
        let first = self
            .publish_effects(slide, &effects, limits, Some(&props))
            .map_err(|e| e.with_property_wire(key.to_owned()))?;
        if rest.is_empty() {
            return Ok(first);
        }
        let next = first.after.set_with_limits(target, rest, limits)?;
        Ok(Commit::new(
            next.after,
            first.source,
            next.target,
            Proof::Combined(vec![first.proof, next.proof].into_boxed_slice()),
            first.operations + next.operations,
        ))
    }
}
