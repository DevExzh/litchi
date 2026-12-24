//! Main-sequence behaviors. Keep the preset, target and the actual playback
//! primitives together so a change of preset also replaces its old behaviors.
use super::validation::{MAX_ANIMATIONS, direction_subtype};
use super::xml::BoundedXml;
use crate::animations::{
    Direction, Effect, EffectInstance, GraphicBuildMode, GraphicChartBuildType, Sequence,
    SequenceContext, Trigger,
};
use crate::{Error, Result};
use std::collections::HashMap;
use std::fmt::Write;

/// A timed effect including the target details of its child behaviors.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Playback {
    pub timing: EffectInstance,
    /// Zero-based paragraph within the target shape, or the entire shape.
    pub paragraph: Option<u32>,
    /// Inclusive final paragraph of a text range.
    pub paragraph_end: Option<u32>,
    /// Native motion path, in slide coordinates.
    pub motion_path: Option<String>,
    /// Chart-wide build mode for a chart target.
    pub chart_build: Option<GraphicChartBuildType>,
}

impl Playback {
    /// Read only the playback information from a slide without retaining a second timing tree.
    ///
    /// # Errors
    /// Returns an error for invalid timing data or exhausted XML limits.
    pub fn read(xml: &[u8], limits: crate::animations::Limits) -> Result<Vec<Self>> {
        super::validation::check_xml_size(xml.len(), limits)?;
        Ok(super::xml::read_effects(xml, true, limits, false)?.into_playback())
    }
}

impl Sequence {
    /// Collect effects in document order with their paragraph, path and chart data.
    #[inline(never)]
    pub fn into_playback(self) -> Vec<Playback> {
        let mut charts = HashMap::new();
        for (i, b) in self.graphic_builds.iter().enumerate() {
            charts.insert(b.shape_id, i);
        }
        let mut targets = self.targets.into_iter();
        let mut out = Vec::with_capacity(self.animations.len());
        for mut timing in self.animations {
            let ((paragraph, paragraph_end), motion_path, delay) =
                targets.next().unwrap_or_default();
            if let Some(ms) = delay {
                timing.delay = ms;
            }
            out.push(Playback {
                chart_build: charts.get(&timing.shape_id).and_then(|i| {
                    match self.graphic_builds[*i].mode {
                        GraphicBuildMode::Chart { build_type, .. } => Some(build_type),
                        GraphicBuildMode::AsOne => Some(GraphicChartBuildType::AllAtOnce),
                        _ => None,
                    }
                }),
                timing,
                paragraph,
                paragraph_end,
                motion_path,
            });
        }
        out
    }
}

#[cold]
#[inline(never)]
pub(crate) fn unsupported() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "edit_animation",
        "cannot safely rewrite this timing tree or its animation behaviors",
    )
}

impl Trigger {
    pub(crate) fn node_type(self) -> &'static str {
        match self {
            Self::OnClick => "clickEffect",
            Self::WithPrevious => "withEffect",
            Self::AfterPrevious => "afterEffect",
        }
    }
}

pub(crate) const NAVIGATION: &str = r#"<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>"#;
const HEAD: &str = r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>"#;
pub(crate) fn empty_shell(xml: &[u8]) -> bool {
    xml.strip_prefix(HEAD.as_bytes())
        .and_then(|s| s.strip_prefix(b"</p:childTnLst></p:cTn>"))
        .and_then(|s| s.strip_prefix(NAVIGATION.as_bytes()))
        == Some(b"</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>".as_slice())
}

const END: &str = "</p:childTnLst></p:cTn></p:par>";

#[inline(never)]
pub(crate) fn render(effects: &[Playback], limit: usize) -> Result<String> {
    if effects.is_empty() {
        return Ok(String::new());
    }
    if effects.len() > MAX_ANIMATIONS {
        return Err(unsupported());
    }
    let mut xml = BoundedXml::new(limit);
    xml.push_str(HEAD);
    xml.push_str(&groups(effects, 2, 0, 0, 2, &[], limit)?);
    xml.push_str("</p:childTnLst></p:cTn>");
    xml.push_str(NAVIGATION);
    xml.push_str("</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>");
    let entries = builds(effects);
    if !entries.is_empty() {
        xml.push_str("<p:bldLst>");
        xml.push_str(&entries);
        xml.push_str("</p:bldLst>");
    }
    xml.push_str("</p:timing>");
    xml.finish()
}

// depth is the number of open parallel groups on entry. The caller
// provides the surrounding end tags when extending an existing click.
pub(crate) fn groups(
    effects: &[Playback],
    mut id: u32,
    depth: u8,
    previous: u64,
    main_id: u32,
    original: &[&str],
    limit: usize,
) -> Result<String> {
    let mut xml = BoundedXml::new(limit);

    let mut start = 0u64;
    let mut end = previous;
    let mut buf = String::new();
    if effects.len() > MAX_ANIMATIONS || id > u32::MAX - 6 * effects.len() as u32 {
        return Err(unsupported());
    }
    for (i, p) in effects.iter().enumerate() {
        let e = &p.timing;
        if e.sequence_context != SequenceContext::Main {
            return Err(unsupported());
        }
        let dur = e.duration.as_milliseconds().ok_or_else(unsupported)?;
        buf.clear();
        if (i == 0 && depth == 0) || e.trigger == Trigger::OnClick {
            if i != 0 {
                buf.push_str(END);
                buf.push_str(END);
            }
            id += 1;
            write!(
                buf,
                r#"<p:par><p:cTn id="{id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>"#
            )
            .unwrap();
            if e.trigger != Trigger::OnClick {
                write!(
                    buf,
                    r#"<p:cond evt="onBegin" delay="0"><p:tn val="{main_id}"/></p:cond>"#
                )
                .unwrap();
            }
            buf.push_str("</p:stCondLst><p:childTnLst>");
            start = 0;
            end = 0;
        } else if e.trigger == Trigger::AfterPrevious {
            if i > 0 {
                buf.push_str(END);
            }
            start = end;
        }
        if start > u64::from(super::MAX_TIMING_MILLISECONDS) {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "trigger",
                "afterPrevious starts beyond the supported timing range",
            ));
        }
        if (i == 0 && depth < 2) || e.trigger != Trigger::WithPrevious {
            id += 1;
            write!(buf, r#"<p:par><p:cTn id="{id}" fill="hold"><p:stCondLst><p:cond delay="{start}"/></p:stCondLst><p:childTnLst>"#).unwrap();
        }
        let count = match e.repeat {
            Some(crate::animations::Repeat::Finite(n)) => n / 1000,
            _ => 1,
        };
        end = end.max(
            start
                + u64::from(e.delay)
                + u64::from(dur) * u64::from(count) * if e.auto_reverse { 2 } else { 1 },
        );
        if let Some(raw) = original.get(i) {
            buf.push_str(raw);
        } else {
            p.write(&mut buf, &mut id, dur)?;
        }
        xml.push_str(&buf);
    }
    if depth < 2 {
        xml.push_str(END);
    }
    if depth < 1 {
        xml.push_str(END);
    }
    xml.finish()
}

pub(crate) fn builds(effects: &[Playback]) -> String {
    let mut xml = String::new();

    for p in effects {
        let sp = p.timing.shape_id;
        let Some(group) = p.timing.group_id else {
            continue;
        };
        let group = group.value();
        if p.chart_build.is_some() {
            xml.push_str(&format!(
                r#"<p:bldGraphic spid="{sp}" grpId="{group}"><p:bldAsOne/></p:bldGraphic>"#
            ));
        } else {
            let extra = if p.paragraph.is_some() {
                r#" build="p""#
            } else {
                r#" animBg="1""#
            };
            xml.push_str(&format!(r#"<p:bldP spid="{sp}" grpId="{group}"{extra}/>"#));
        }
    }
    xml
}

impl Playback {
    pub(crate) fn subtype(&self) -> Result<u32> {
        let e = &self.timing;
        let class = e.effect.preset_class();
        let preset = e.effect.preset_id();
        Ok(match e.direction.as_ref() {
            Some(dir) => {
                direction_subtype(&Effect::from_preset_id(preset), dir).ok_or_else(unsupported)?
            },
            None => match (class, preset) {
                ("entr" | "exit", 4 | 6 | 8 | 13) => 16,
                ("entr" | "exit", 21) => 4,
                ("entr" | "exit", 3 | 5 | 19) => 10,
                _ => 0,
            },
        })
    }

    #[inline(never)]
    fn write(&self, out: &mut String, id: &mut u32, dur: u32) -> Result<()> {
        let e = &self.timing;
        let class = e.effect.preset_class();
        let preset = e.effect.preset_id();
        if *id > u32::MAX - 4 {
            return Err(unsupported());
        }
        let trigger = e.trigger.node_type();
        let subtype = self.subtype()?;
        *id += 1;
        write!(out, r#"<p:par><p:cTn id="{id}" presetID="{preset}" presetClass="{class}" presetSubtype="{subtype}" fill="hold""#).unwrap();
        if let Some(group) = e.group_id {
            write!(out, r#" grpId="{}""#, group.value()).unwrap();
        }
        if (preset == 1 && matches!(class, "entr" | "exit")) || dur == 0 {
            write!(out, r#" dur="{dur}""#).unwrap();
        }
        if let Some(v) = e.restart {
            write!(out, r#" restart="{}""#, v.as_str()).unwrap();
        }
        if let Some(v) = e.repeat {
            write!(out, r#" repeatCount="{}""#, v.write_value()).unwrap();
        }
        if e.auto_reverse {
            out.push_str(r#" autoRev="1""#);
        }
        for (name, f) in [("accel", e.acceleration), ("decel", e.deceleration)] {
            if let Some(f) = f {
                write!(out, r#" {name}="{}""#, f.thousandths_percent()).unwrap();
            }
        }
        write!(out,r#" nodeType="{trigger}"><p:stCondLst><p:cond delay="{}"/></p:stCondLst><p:childTnLst>"#,e.delay).unwrap();
        self.behaviors(out, id, dur, subtype)?;
        out.push_str(END);
        Ok(())
    }

    #[inline(never)]
    pub(crate) fn behaviors(
        &self,
        out: &mut String,
        id: &mut u32,
        dur: u32,
        subtype: u32,
    ) -> Result<()> {
        if *id > u32::MAX - 3 {
            return Err(unsupported());
        }
        let e = &self.timing;
        let class = e.effect.preset_class();
        let preset = e.effect.preset_id();
        let sp = e.shape_id;
        let target = match self.paragraph {
            Some(n) => format!(
                r#"<p:tgtEl><p:spTgt spid="{sp}"><p:txEl><p:pRg st="{n}" end="{n}"/></p:txEl></p:spTgt></p:tgtEl>"#
            ),
            None => format!(r#"<p:tgtEl><p:spTgt spid="{sp}"/></p:tgtEl>"#),
        };
        let exit = class == "exit";
        if class == "entr" {
            visibility(out, id, &target, "visible", 0);
        }
        match (class, preset) {
            ("entr" | "exit", 1) => {},
            ("entr" | "exit", 11 | 19 | 26 | 30) | ("emph", 26 | 32 | 34) => {
                let (attr, frames): (&str, &[&str]) = match (class, preset) {
                    ("emph", 26) => ("ppt_w", &["#ppt_w", "1.15*#ppt_w", "#ppt_w"]),
                    ("emph", 32) => ("r", &["0", "5", "-5", "5", "0"]),
                    ("emph", 34) => (
                        "ppt_y",
                        &["#ppt_y", "#ppt_y-0.05", "#ppt_y", "#ppt_y+0.05", "#ppt_y"],
                    ),
                    (_, 11) => ("style.opacity", &["0", "1", "0"]),
                    (_, 19) => ("ppt_w", &["0", "#ppt_w", "0", "#ppt_w"]),
                    (_, 26) => (
                        "ppt_y",
                        &[
                            "0-#ppt_h/2",
                            "#ppt_y",
                            "#ppt_y-0.15",
                            "#ppt_y",
                            "#ppt_y-0.04",
                            "#ppt_y",
                        ],
                    ),
                    _ => ("ppt_y", &["#ppt_y+0.15", "#ppt_y-0.03", "#ppt_y"]),
                };
                axis(out, id, dur, &target, attr, frames, exit);
                if class == "emph" && preset == 26 {
                    axis(
                        out,
                        id,
                        dur,
                        &target,
                        "ppt_h",
                        &["#ppt_h", "1.15*#ppt_h", "#ppt_h"],
                        false,
                    );
                }
            },
            ("entr" | "exit", 23) => {
                for (attr, normal, large, small) in [
                    ("ppt_w", "#ppt_w", "2*#ppt_w", "2/3*#ppt_w"),
                    ("ppt_h", "#ppt_h", "2*#ppt_h", "2/3*#ppt_h"),
                ] {
                    let off = match subtype {
                        32 => large,
                        272 => small,
                        16 => "0",
                        _ => return Err(unsupported()),
                    };
                    axis(out, id, dur, &target, attr, &[off, normal], exit);
                }
            },
            ("entr" | "exit", 2) => {
                let (x, y) = match e.direction {
                    Some(Direction::Left) => ("0-#ppt_w/2", "#ppt_y"),
                    Some(Direction::Right) => ("1+#ppt_w/2", "#ppt_y"),
                    Some(Direction::Up) => ("#ppt_x", "0-#ppt_h/2"),
                    Some(Direction::Down) => ("#ppt_x", "1+#ppt_h/2"),
                    _ => return Err(unsupported()),
                };
                for (axis_name, off) in [("ppt_x", x), ("ppt_y", y)] {
                    axis(
                        out,
                        id,
                        dur,
                        &target,
                        axis_name,
                        &[off, &format!("#{axis_name}")],
                        exit,
                    );
                }
            },
            _ => {
                *id += 1;
                let fill = if matches!(class, "entr" | "exit") {
                    ""
                } else {
                    r#" fill="hold""#
                };
                let behavior = format!(r#"<p:cBhvr><p:cTn id="{id}" dur="{dur}"{fill}/>{target}"#);
                match (class,preset) {
                    ("emph",8) => write!(out,r#"<p:animRot by="21600000">{behavior}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>"#).unwrap(),
                    ("emph",6) => write!(out,r#"<p:animScale>{behavior}</p:cBhvr><p:by x="150000" y="150000"/></p:animScale>"#).unwrap(),
                    ("path",_) => {
                        let path = self.motion_path.as_deref().ok_or_else(unsupported)?;
                        write!(out,r#"<p:animMotion origin="layout" path="{}" pathEditMode="relative">{behavior}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>"#, quick_xml::escape::escape(path)).unwrap();
                    },
                    ("entr"|"exit",_) => {
                        let transition = if exit {"out"} else {"in"};
                        let filter = match preset {
                            3 => "blinds(horizontal)",4=>"box(in)",5=>"checkerboard(across)",6=>"circle(in)",8=>"diamond(in)",9=>"dissolve",10=>"fade",13=>"plus(in)",
                            16 if subtype == 21 => "barn(inVertical)",
                            16 if subtype == 37 => "barn(outVertical)",
                            16 if subtype == 42 => "barn(outHorizontal)",
                            16 => "barn(inHorizontal)",20=>"wedge",21=>"wheel(4)",
                            22 => match subtype { 1=>"wipe(up)",2=>"wipe(right)",4=>"wipe(down)",8=>"wipe(left)",_=>return Err(unsupported()) },
                            _ => return Err(unsupported()),
                        };
                        write!(out,r#"<p:animEffect transition="{transition}" filter="{filter}">{behavior}</p:cBhvr></p:animEffect>"#).unwrap();
                    },
                    _=>return Err(unsupported()),
                }
            },
        }
        if exit {
            visibility(out, id, &target, "hidden", dur.saturating_sub(1));
        }
        Ok(())
    }
}

#[inline(never)]
fn visibility(out: &mut String, id: &mut u32, target: &str, value: &str, delay: u32) {
    *id += 1;
    write!(out,r#"<p:set><p:cBhvr><p:cTn id="{id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst></p:cTn>{target}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="{value}"/></p:to></p:set>"#).unwrap();
}

fn axis(
    out: &mut String,
    id: &mut u32,
    dur: u32,
    target: &str,
    attr: &str,
    frames: &[&str],
    reverse: bool,
) {
    *id += 1;
    write!(out,r#"<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{id}" dur="{dur}" fill="hold"/>{target}<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>"#).unwrap();
    let last = frames.len() - 1;
    for i in 0..=last {
        let tm = i * 100000 / last;
        let v = frames[if reverse { last - i } else { i }];
        write!(
            out,
            r#"<p:tav tm="{tm}"><p:val><p:strVal val="{v}"/></p:val></p:tav>"#
        )
        .unwrap();
    }
    out.push_str("</p:tavLst></p:anim>");
}
