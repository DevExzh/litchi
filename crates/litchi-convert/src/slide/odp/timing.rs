//! Drawing-page transitions and the shape-targeted SMIL animation subset.

use super::*;
use crate::{Category, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use litchi_pptx::animations::{Duration, Effect, EffectInstance, Sequence, Trigger};
use std::collections::HashMap;
use std::fmt::Write as _;

pub(super) fn transition_attrs(
    out: &mut String,
    t: Transition,
    loc: Location,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    use TransitionEffect::*;
    let effect = match t.effect {
        None | Cut => "none",
        Fade => "fade",
        Push => "pushWipe",
        Wipe => "barWipe",
        Split => "barnDoorWipe",
        RandomBar => "randomBarWipe",
        Cover => "slideWipe",
        Pull => "slideWipe",
        Dissolve => "dissolve",
        Checker => "checkerBoardWipe",
        Blinds => "blindsWipe",
        Strips => "diagonalWipe",
        Zoom => "irisWipe",
        Circle => "ellipseWipe",
        Diamond => "irisWipe",
        Wheel => "pinWheelWipe",
        Random | Plus | Wedge | Newsflash => {
            rec.degraded(Category::Transitions, loc, Reason::Approximated)?;
            "fade"
        },
    };
    if effect != "none" {
        attr(out, "smil:type", effect);
    }
    if let Some(d) = t.direction {
        let subtype = match (t.effect, d) {
            (Push | Cover | Pull, Direction::Left) => "fromRight",
            (Push | Cover | Pull, Direction::Right) => "fromLeft",
            (Push | Cover | Pull, Direction::Up) => "fromBottom",
            (Push | Cover | Pull, Direction::Down) => "fromTop",
            (Wipe, Direction::Left | Direction::Right) => "leftToRight",
            (Wipe, Direction::Up | Direction::Down) => "topToBottom",
            _ => "",
        };
        if subtype.is_empty() {
            rec.degraded(Category::Transitions, loc, Reason::Approximated)?;
        } else {
            attr(out, "smil:subtype", subtype);
        }
    }
    attr(
        out,
        "presentation:transition-speed",
        match t.speed {
            Speed::Slow => "slow",
            Speed::Medium => "medium",
            Speed::Fast => "fast",
        },
    );
    attr(
        out,
        "presentation:transition-type",
        match (t.after_ms, t.on_click) {
            (Some(_), true) => "semi-automatic",
            (Some(_), false) => "automatic",
            _ => "manual",
        },
    );
    if let Some(ms) = t.after_ms {
        attr(
            out,
            "presentation:duration",
            &format!("PT{}S", f64::from(ms) / 1000.),
        );
    }
    Ok(())
}

pub(super) fn transition(
    styles: &crate::shared::odf::read::Styles<'_>,
    style: &str,
    loc: Location,
    rec: &mut Recorder<'_>,
) -> Result<Option<Transition>> {
    let a = |ns, k| styles.property("drawing-page", style, "drawing-page-properties", ns, k);
    let mode = a(PRESENTATIONNS, "transition-type");
    let speed = a(PRESENTATIONNS, "transition-speed");
    let ty = a(SMILNS, "type").or_else(|| a(PRESENTATIONNS, "transition-style"));
    if ty.is_none() && mode.is_none_or(|s| s == "manual") && speed.is_none() {
        return Ok(None);
    }
    use TransitionEffect as E;
    let effect = match ty {
        None | Some("none") => E::None,
        Some("fade" | "fade-from-center") => E::Fade,
        Some("pushWipe") => E::Push,
        Some("barWipe") => E::Wipe,
        Some("barnDoorWipe") => E::Split,
        Some("randomBarWipe") => E::RandomBar,
        Some("slideWipe") => E::Cover,
        Some("dissolve") => E::Dissolve,
        Some("checkerBoardWipe") => E::Checker,
        Some("blindsWipe") => E::Blinds,
        Some("diagonalWipe") => E::Strips,
        Some("irisWipe") => E::Diamond,
        Some("ellipseWipe") => E::Circle,
        Some("pinWheelWipe") => E::Wheel,
        _ => {
            rec.degraded(Category::Transitions, loc, Reason::Approximated)?;
            E::Fade
        },
    };
    let direction = match a(SMILNS, "subtype") {
        Some("fromRight") => Some(Direction::Left),
        Some("fromLeft" | "leftToRight") => Some(Direction::Right),
        Some("fromBottom") => Some(Direction::Up),
        Some("fromTop" | "topToBottom") => Some(Direction::Down),
        _ => None,
    };
    Ok(Some(Transition {
        effect,
        direction,
        speed: match speed {
            Some("slow") => Speed::Slow,
            Some("fast") => Speed::Fast,
            _ => Speed::Medium,
        },
        on_click: mode != Some("automatic"),
        after_ms: a(PRESENTATIONNS, "duration")
            .and_then(|s| litchi_odf_common::datatype::Duration::decode(s).ok())
            .and_then(|v| u32::try_from(v.num_milliseconds()).ok()),
    }))
}

pub(super) fn write(
    out: &mut String,
    seq: &Sequence,
    slide: usize,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let loc = Location::Slide { slide };
    if seq.timing_tree.is_some()
        || !seq.paragraph_builds.is_empty()
        || !seq.diagram_builds.is_empty()
        || !seq.graphic_builds.is_empty()
        || !seq.ole_chart_builds.is_empty()
    {
        rec.degraded(Category::Animations, loc, Reason::Approximated)?;
    }
    out.push_str(r#"<anim:par presentation:node-type="timing-root"><anim:seq presentation:node-type="main-sequence">"#);
    for a in &seq.animations {
        let (preset, filter) = match a.effect {
            Effect::Appear => ("appear", ""),
            Effect::Fade => ("fade-in", "fade"),
            Effect::Wipe => ("wipe", "barWipe"),
            Effect::Split => ("split", "barnDoorWipe"),
            _ => {
                rec.dropped(Category::Animations, loc, Reason::NotYetSupported)?;
                continue;
            },
        };
        let trigger = match a.trigger {
            Trigger::OnClick => "on-click",
            Trigger::WithPrevious => "with-previous",
            Trigger::AfterPrevious => "after-previous",
        };
        let begin = if a.trigger == Trigger::OnClick {
            "next"
        } else {
            "0s"
        };
        let dur = match a.duration {
            Duration::Finite(n) => format!("{}s", f64::from(n) / 1000.),
            Duration::Indefinite => "indefinite".into(),
        };
        let _ = write!(
            out,
            r#"<anim:par smil:begin="{begin}"><anim:par smil:begin="{}s" smil:fill="hold" presentation:node-type="{trigger}" presentation:preset-class="entrance" presentation:preset-id="ooo-entrance-{preset}">"#,
            f64::from(a.delay) / 1000.
        );
        if filter.is_empty() {
            let _ = write!(
                out,
                r#"<anim:set smil:targetElement="s{slide}i{}" smil:attributeName="visibility" smil:to="visible" smil:dur="{dur}" smil:fill="hold"/>"#,
                a.shape_id
            );
        } else {
            let _ = write!(
                out,
                r#"<anim:transitionFilter smil:targetElement="s{slide}i{}" smil:type="{filter}" smil:dur="{dur}" smil:fill="hold"/>"#,
                a.shape_id
            );
        }
        out.push_str("</anim:par></anim:par>");
    }
    out.push_str("</anim:seq></anim:par>");
    Ok(())
}

fn millis(s: &str) -> Option<u32> {
    if let Some(n) = s.strip_suffix("ms") {
        return n.parse().ok();
    }
    let v = s.strip_suffix('s')?.parse::<f64>().ok()?;
    if v < 0. || !v.is_finite() {
        return None;
    }
    Some((v * 1000.).round() as u32)
}

pub(super) fn read(
    page: Node<'_, '_>,
    ids: &HashMap<String, u32>,
    slide: usize,
    rec: &mut Recorder<'_>,
) -> Result<Option<Sequence>> {
    let mut seq = Sequence::new();
    for n in page.descendants().filter(|n| {
        n.tag_name().namespace() == Some(ANIMNS)
            && !matches!(n.tag_name().name(), "par" | "seq" | "iterate")
    }) {
        let loc = Location::Slide { slide };
        let effect = match (n.tag_name().name(), n.attribute((SMILNS, "type"))) {
            ("set", _)
                if n.attribute((SMILNS, "attributeName")) == Some("visibility")
                    && n.attribute((SMILNS, "to")) == Some("visible") =>
            {
                Effect::Appear
            },
            ("transitionFilter", Some("fade")) => Effect::Fade,
            ("transitionFilter", Some("barWipe")) => Effect::Wipe,
            ("transitionFilter", Some("barnDoorWipe")) => Effect::Split,
            _ => {
                rec.dropped(Category::Animations, loc, Reason::NotYetSupported)?;
                continue;
            },
        };
        let Some(&id) = n
            .attribute((SMILNS, "targetElement"))
            .and_then(|n| ids.get(n))
        else {
            rec.dropped(Category::Animations, loc, Reason::UnreadableSource)?;
            continue;
        };
        let mut a = EffectInstance::new(id, effect);
        let parent = n
            .ancestors()
            .find(|p| p.attribute((PRESENTATIONNS, "node-type")).is_some());
        a.trigger = match parent.and_then(|p| p.attribute((PRESENTATIONNS, "node-type"))) {
            Some("with-previous") => Trigger::WithPrevious,
            Some("after-previous") => Trigger::AfterPrevious,
            _ => Trigger::OnClick,
        };
        a.delay = parent
            .and_then(|p| p.attribute((SMILNS, "begin")))
            .and_then(millis)
            .unwrap_or(0);
        if let Some(dur) = n.attribute((SMILNS, "dur")) {
            a.duration = millis(dur).map_or(Duration::Indefinite, Duration::Finite);
        }
        seq.add(a);
    }
    Ok((!seq.is_empty()).then_some(seq))
}
