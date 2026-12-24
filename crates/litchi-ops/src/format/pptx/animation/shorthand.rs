//! The short form replaces a shape's main effects, including their timing defaults.
use super::super::write::Proof;
use super::*;
use crate::Key;

fn parse(s: &str) -> Result<Props<'_>> {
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
            "with" | "after" | "click" | "onclick" | "withprevious" | "afterprevious"
            | "afterprev" | "withprev" => ("trigger", token),
            _ if props::class_name(token).is_some() => ("class", token),
            "left" | "right" | "up" | "down" | "l" | "r" | "u" | "d" | "top" | "bottom" => {
                ("direction", token)
            },
            _ if token.parse::<u32>().is_ok() => ("duration", token),
            _ => token
                .split_once('=')
                .ok_or_else(|| unsupported("animation"))?,
        };
        props.push(Key::wire(k), v);
    }
    Ok(props)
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
        charge(&props, limits)?;
        for (k, v) in props {
            if k.eq_ignore_ascii_case("animation") {
                if animation.replace((k, v)).is_some() {
                    return Err(error(Code::InvalidArgument, "animation assigned twice"));
                }
            } else {
                rest.push(k, v);
            }
        }
        let (key, v) = animation.ok_or_else(|| unsupported("animation"))?;
        let key = key.as_str();
        let path = target.path().ok_or_else(|| unsupported(key))?;
        let shape = crate::path::resolve::get(&Nav::new(self), path)?;
        let slide = shape.slide().ok_or_else(|| unsupported(key))?;
        let id = shape
            .shape()
            .and_then(|t| t.view().id())
            .ok_or_else(|| unsupported(key))?;
        let original = self.animation_effects(slide)?;
        let mut effects = original.as_ref().clone();
        effects.retain(|p| p.timing.shape_id != id);
        if original.iter().any(|p| {
            p.timing.shape_id == id
                && p.timing.sequence_context != litchi_pptx::animations::SequenceContext::Main
        }) {
            return Err(error(
                Code::UnsupportedProperty,
                "the shape has effects outside the main sequence, which cannot be replaced",
            )
            .with_property_wire(key.to_owned()));
        }
        let s = v
            .as_text()
            .ok_or_else(|| unsupported(key))?
            .to_ascii_lowercase();
        if !matches!(s.as_str(), "none" | "false") {
            let mut p = new_effect(id, None, None);
            p.timing.order = 0;
            p.timing.duration = 400u32.into();
            if !effects.is_empty() {
                p.timing.trigger = litchi_pptx::animations::Trigger::AfterPrevious;
            }
            let parsed = parse(&s).and_then(|values| props::apply(&mut p, &values));
            parsed.map_err(|e| e.with_property_wire(key))?;
            if original.len() == effects.len() + 1
                && let Some(last) = original.last()
                && last.timing.shape_id == id
            {
                p.timing.order = last.timing.order;
                p.timing.group_id = last.timing.group_id;
                if p != *last {
                    p.timing.order = 0;
                    p.timing.group_id = Some(0u32.into());
                }
            }
            effects.push(p);
        }
        let first = self
            .publish_effects(slide, &effects, limits, None)
            .map_err(|_| unsupported(key))?;
        if rest.is_empty() {
            return Ok(first);
        }
        let next = first.after.set_inner(target, rest, limits)?;
        Ok(Commit::new(
            next.after,
            first.source,
            next.target,
            Proof::Combined(vec![first.proof, next.proof].into_boxed_slice()),
            first.operations + next.operations,
        ))
    }
}
