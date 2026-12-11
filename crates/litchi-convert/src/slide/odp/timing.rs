//! Drawing-page transitions and the shape-targeted SMIL animation subset.

use super::*;
use crate::{Category, Error, FileFormat, Location, Reason, Result, report::Recorder};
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
    targets: &HashMap<u32, Option<usize>>,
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
        let Some(Some(id)) = targets.get(&a.shape_id) else {
            rec.dropped(Category::Animations, loc, Reason::UnreadableSource)?;
            continue;
        };
        let target = format!("shape{id}");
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
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Option<Sequence>> {
    let loc = Location::Slide { slide };
    let is_effect = |n: &Node<'_, '_>| {
        matches!(
            n.raw.attribute((PRESENTATIONNS, "node-type")),
            Some("on-click" | "with-previous" | "after-previous")
        )
    };
    let is_behavior = |n: &Node<'_, '_>| {
        n.tag_name().namespace() == Some(ANIMNS)
            && !matches!(n.tag_name().name(), "par" | "seq" | "iterate")
    };
    let mut seq = Sequence::new();
    let mut filters = Vec::new();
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
            Some(_) => {
                rec.degraded(Category::Animations, loc, Reason::Approximated)?;
                1
            },
        };
        let explained = behaviors.len()
            == usize::from(filter.is_some())
                + usize::from(sets(if exit { "hidden" } else { "visible" }));
        let known = matches!(
            node.attribute((PRESENTATIONNS, "preset-class")),
            None | Some("entrance" | "exit")
        );
        if !known
            || !explained
            || (filter.is_none() && !sets(if exit { "hidden" } else { "visible" }))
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
        if target == FileFormat::Pptx {
            let mapped = filter.and_then(|n| pptx_filter(*n));
            if id != 1 && mapped.is_none() {
                rec.degraded(Category::Animations, loc, Reason::Approximated)?;
            }
            filters.push(mapped);
        }
        // These ODF timing containers express the same click group and
        // zero-delay sequence represented by the effect instance.
        node.consumed();
        for parent in node
            .ancestors()
            .skip(1)
            .take_while(|p| p.tag_name().namespace() == Some(ANIMNS))
        {
            if parent.has_tag_name((ANIMNS, "par")) || parent.has_tag_name((ANIMNS, "seq")) {
                parent.consumed();
                if matches!(
                    parent.raw.attribute((PRESENTATIONNS, "node-type")),
                    Some("timing-root" | "main-sequence")
                ) {
                    parent.attribute((PRESENTATIONNS, "node-type"));
                }
                match parent.raw.attribute((SMILNS, "begin")) {
                    Some("next") if a.trigger == Trigger::OnClick => {
                        parent.attribute((SMILNS, "begin"));
                    },
                    Some(v) if millis(v) == Some(0) => {
                        parent.attribute((SMILNS, "begin"));
                    },
                    _ => {},
                }
            }
        }
        if node.raw.attribute((SMILNS, "fill")) == Some("hold") {
            node.attribute((SMILNS, "fill"));
        }
        if matches!(
            (node.raw.attribute((PRESENTATIONNS, "preset-id")), class, id),
            (Some("ooo-entrance-fade-in"), "entr", 10)
                | (Some("ooo-exit-fade-out"), "exit", 10)
                | (Some("ooo-entrance-appear"), "entr", 1)
                | (Some("ooo-exit-disappear"), "exit", 1)
        ) {
            node.attribute((PRESENTATIONNS, "preset-id"));
        }
        for behavior in &behaviors {
            behavior.consumed();
            if behavior.has_tag_name((ANIMNS, "set")) {
                let when = if exit {
                    a.duration.as_milliseconds()
                } else {
                    Some(0)
                };
                if behavior.raw.attribute((SMILNS, "begin")).and_then(millis) == when {
                    behavior.attribute((SMILNS, "begin"));
                }
                if behavior.raw.attribute((SMILNS, "dur")).and_then(millis) == Some(1) {
                    behavior.attribute((SMILNS, "dur"));
                }
                if behavior.raw.attribute((SMILNS, "fill")) == Some("hold") {
                    behavior.attribute((SMILNS, "fill"));
                }
            } else if behavior.has_tag_name((ANIMNS, "transitionFilter")) {
                let mode = if exit { "out" } else { "in" };
                if behavior.raw.attribute((SMILNS, "mode")) == Some(mode) {
                    behavior.attribute((SMILNS, "mode"));
                }
                if id == 10 && behavior.raw.attribute((SMILNS, "subtype")) == Some("crossfade") {
                    behavior.attribute((SMILNS, "subtype"));
                }
            }
        }
        seq.add(a);
    }
    if filters.iter().any(Option::is_some) {
        seq = with_filters(&seq, &filters)?;
    }
    Ok((!seq.is_empty()).then_some(seq))
}

fn pptx_filter(n: Node<'_, '_>) -> Option<&'static str> {
    let forward = match n.attribute((SMILNS, "direction")) {
        Some("reverse") => false,
        None | Some("forward") => true,
        _ => return None,
    };
    match (
        n.attribute((SMILNS, "type"))?,
        n.attribute((SMILNS, "subtype")),
        forward,
    ) {
        ("fade", None | Some("crossfade"), _) => Some("fade"),
        ("barWipe", None | Some("leftToRight"), true) => Some("wipe(left)"),
        ("barWipe", None | Some("leftToRight"), false) => Some("wipe(right)"),
        ("barWipe", Some("topToBottom"), true) => Some("wipe(up)"),
        ("barWipe", Some("topToBottom"), false) => Some("wipe(down)"),
        ("barnDoorWipe", None | Some("vertical"), true) => Some("barn(outVertical)"),
        ("barnDoorWipe", None | Some("vertical"), false) => Some("barn(inVertical)"),
        ("barnDoorWipe", Some("horizontal"), true) => Some("barn(outHorizontal)"),
        ("barnDoorWipe", Some("horizontal"), false) => Some("barn(inHorizontal)"),
        _ => None,
    }
}

/// Add the visual behavior to the author's click sequence. The parsed timing
/// subtree retains both behaviors when the PPTX writer serializes the slide.
fn with_filters(seq: &Sequence, filters: &[Option<&str>]) -> Result<Sequence> {
    use litchi_pptx::animations::Limits;
    let err = |e| Error::write(FileFormat::Pptx, e);
    let limits = Limits::DEFAULT;
    let timing = seq.to_xml(limits).map_err(err)?;
    let source = format!(
        r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">{timing}</p:sld>"#
    );
    let doc = roxmltree::Document::parse(&source).map_err(|e| {
        Error::write(
            FileFormat::Pptx,
            litchi_core::Error::InvalidFormat(e.to_string()),
        )
    })?;
    let mut id = doc
        .descendants()
        .filter_map(|n| n.attribute("id")?.parse::<u32>().ok())
        .max()
        .unwrap_or(0);
    let mut out = String::new();
    let mut start = 0;
    let sets = doc.descendants().filter(|n| n.tag_name().name() == "set");
    for ((set, a), filter) in sets.zip(&seq.animations).zip(filters) {
        let Some(filter) = filter else { continue };
        let exit = a.effect.preset_class() == "exit";
        let dir = if exit { "out" } else { "in" };
        let duration = match a.duration {
            Duration::Finite(ms) => ms.to_string(),
            Duration::Indefinite => "indefinite".into(),
        };
        id += 1;
        let span = set.range();
        out.push_str(&source[start..span.start]);
        if !exit {
            out.push_str(&source[span.clone()]);
        }
        let _ = write!(
            out,
            r#"<p:animEffect transition="{dir}" filter="{filter}"><p:cBhvr><p:cTn id="{id}" dur="{duration}" fill="hold"/><p:tgtEl><p:spTgt spid="{}"/></p:tgtEl></p:cBhvr></p:animEffect>"#,
            a.shape_id
        );
        if exit {
            // Hide the shape once its exit filter finishes.
            let delay = set
                .descendants()
                .find_map(|n| n.attribute_node("delay"))
                .ok_or_else(|| {
                    Error::write(
                        FileFormat::Pptx,
                        litchi_core::Error::InvalidFormat(
                            "missing visibility timing condition".into(),
                        ),
                    )
                })?
                .range_value();
            out.push_str(&source[span.start..delay.start]);
            out.push_str(&duration);
            out.push_str(&source[delay.end..span.end]);
        }
        start = span.end;
    }
    out.push_str(&source[start..]);
    Sequence::parse_timing_xml(&out, limits).map_err(err)
}
