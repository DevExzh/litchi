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
        let class = a.effect.preset_class();
        let Some(&(_, _, preset, filter)) = PRESETS
            .iter()
            .find(|(c, id, ..)| *c == class && *id == a.effect.preset_id())
        else {
            rec.dropped(Category::Animations, loc, Reason::NotYetSupported)?;
            continue;
        };
        let exit = class == "exit";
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
        let (dur, seconds) = match a.duration {
            Duration::Finite(n) => (
                format!("{}s", f64::from(n) / 1000.),
                format!("{}s", f64::from(n) / 1000.),
            ),
            Duration::Indefinite => ("indefinite".into(), "0s".into()),
        };
        let _ = write!(
            out,
            r#"<anim:par smil:begin="{begin}"><anim:par smil:begin="{}s" smil:fill="hold" presentation:node-type="{trigger}" presentation:preset-class="{}" presentation:preset-id="{preset}">"#,
            f64::from(a.delay) / 1000.,
            if exit { "exit" } else { "entrance" },
        );
        let target = format!("s{slide}i{}", a.shape_id);
        // Without a filter the set carries the effect's duration.
        let step = if filter.is_empty() {
            dur.as_str()
        } else {
            "0.001s"
        };
        let visibility = |out: &mut String, begin: &str| {
            let _ = write!(
                out,
                r#"<anim:set smil:begin="{begin}" smil:dur="{step}" smil:fill="hold" smil:targetElement="{target}" smil:attributeName="visibility" smil:to="{}"/>"#,
                if exit { "hidden" } else { "visible" }
            );
        };
        // Impress shows an entering shape before its filter runs and hides
        // a leaving shape once its filter ends.
        if !exit {
            visibility(out, "0s");
        }
        if !filter.is_empty() {
            let _ = write!(
                out,
                r#"<anim:transitionFilter smil:targetElement="{target}" smil:type="{filter}" smil:dur="{dur}" smil:fill="hold"{}/>"#,
                if exit { r#" smil:mode="out""# } else { "" }
            );
        }
        if exit {
            visibility(out, if filter.is_empty() { "0s" } else { &seconds });
        }
        out.push_str("</anim:par></anim:par>");
    }
    out.push_str("</anim:seq></anim:par>");
    Ok(())
}

/// The DrawingML preset class and identifier of each effect, with the
/// Impress preset and transition filter that play it.
const PRESETS: &[(&str, u32, &str, &str)] = &[
    ("entr", 1, "ooo-entrance-appear", ""),
    ("entr", 10, "ooo-entrance-fade-in", "fade"),
    ("entr", 22, "ooo-entrance-wipe", "barWipe"),
    ("entr", 16, "ooo-entrance-split", "barnDoorWipe"),
    ("exit", 1, "ooo-exit-disappear", ""),
    ("exit", 10, "ooo-exit-fade-out", "fade"),
    ("exit", 22, "ooo-exit-wipe", "barWipe"),
    ("exit", 16, "ooo-exit-split", "barnDoorWipe"),
];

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
    let loc = Location::Slide { slide };
    let is_effect = |n: &Node<'_, '_>| {
        matches!(
            n.attribute((PRESENTATIONNS, "node-type")),
            Some("on-click" | "with-previous" | "after-previous")
        )
    };
    let is_behavior = |n: &Node<'_, '_>| {
        n.tag_name().namespace() == Some(ANIMNS)
            && !matches!(n.tag_name().name(), "par" | "seq" | "iterate")
    };
    let mut seq = Sequence::new();
    // Behaviors outside an effect node have nothing to start them.
    for _ in page
        .descendants()
        .filter(|n| is_behavior(n) && !n.ancestors().any(|a| is_effect(&a)))
    {
        rec.dropped(Category::Animations, loc, Reason::NotYetSupported)?;
    }
    for node in page.descendants().filter(is_effect) {
        // One effect node plays one preset; nested effect nodes are their own.
        let behaviors: Vec<_> = node
            .descendants()
            .filter(|n| is_behavior(n) && n.ancestors().find(is_effect) == Some(node))
            .collect();
        let filter = behaviors
            .iter()
            .find(|n| n.has_tag_name((ANIMNS, "transitionFilter")));
        let sets = |to: &str| {
            behaviors.iter().any(|n| {
                n.has_tag_name((ANIMNS, "set"))
                    && n.attribute((SMILNS, "attributeName")) == Some("visibility")
                    && n.attribute((SMILNS, "to")) == Some(to)
            })
        };
        let exit = match node.attribute((PRESENTATIONNS, "preset-class")) {
            Some("exit") => true,
            Some("entrance") => false,
            _ => {
                filter.is_some_and(|f| f.attribute((SMILNS, "mode")) == Some("out"))
                    || sets("hidden")
            },
        };
        let class = if exit { "exit" } else { "entr" };
        let id = match filter.map(|f| f.attribute((SMILNS, "type"))) {
            None => 1,
            Some(Some("fade")) => 10,
            Some(Some("barWipe")) => 22,
            Some(Some("barnDoorWipe")) => 16,
            Some(_) => 0,
        };
        let explained = behaviors.len()
            == usize::from(filter.is_some())
                + usize::from(sets(if exit { "hidden" } else { "visible" }));
        let known = matches!(
            node.attribute((PRESENTATIONNS, "preset-class")),
            None | Some("entrance" | "exit")
        );
        if id == 0
            || !known
            || !explained
            || (id == 1 && !sets(if exit { "hidden" } else { "visible" }))
        {
            rec.dropped(Category::Animations, loc, Reason::NotYetSupported)?;
            continue;
        }
        let Some(&shape) = behaviors
            .first()
            .and_then(|n| n.attribute((SMILNS, "targetElement")))
            .and_then(|n| ids.get(n))
        else {
            rec.dropped(Category::Animations, loc, Reason::UnreadableSource)?;
            continue;
        };
        if behaviors.iter().any(|n| {
            n.attribute((SMILNS, "targetElement"))
                .and_then(|t| ids.get(t))
                != Some(&shape)
        }) {
            rec.degraded(Category::Animations, loc, Reason::Approximated)?;
        }
        let effect = match (class, id) {
            ("entr", 1) => Effect::Appear,
            ("entr", 10) => Effect::Fade,
            ("entr", 22) => Effect::Wipe,
            ("entr", 16) => Effect::Split,
            (class, id) => Effect::Custom(format!("{class}:{id}")),
        };
        let mut a = EffectInstance::new(shape, effect);
        a.trigger = match node.attribute((PRESENTATIONNS, "node-type")) {
            Some("with-previous") => Trigger::WithPrevious,
            Some("after-previous") => Trigger::AfterPrevious,
            _ => Trigger::OnClick,
        };
        a.delay = node
            .attribute((SMILNS, "begin"))
            .and_then(millis)
            .unwrap_or(0);
        if let Some(dur) = filter
            .or_else(|| behaviors.first())
            .and_then(|n| n.attribute((SMILNS, "dur")))
        {
            a.duration = millis(dur).map_or(Duration::Indefinite, Duration::Finite);
        }
        seq.add(a);
    }
    Ok((!seq.is_empty()).then_some(seq))
}
