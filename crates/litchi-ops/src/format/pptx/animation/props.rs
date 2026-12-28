//! Animation keys and their joint preset, target and timing constraints.
use super::unsupported;
use crate::{
    Code, Error, Props, Result,
    node::{Value, spec::PropSpec},
    value::ValueType,
};
use litchi_pptx::animations::{
    self as a, Direction, Effect, GraphicChartBuildType as Build, Playback, Repeat, Restart,
    Trigger,
};
use std::borrow::Cow;

const fn key(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.set = true;
    spec.access.add = true;
    spec
}

pub(crate) static KEYS: &[PropSpec] = &[
    key("effect", ValueType::Text),
    key("class", ValueType::Text),
    key("presetId", ValueType::Int),
    key("trigger", ValueType::Text),
    key("duration", ValueType::Int),
    key("delay", ValueType::Int),
    key("direction", ValueType::Text),
    key("repeat", ValueType::Text),
    key("restart", ValueType::Text),
    key("autoReverse", ValueType::Bool),
    key("easein", ValueType::Int),
    key("easeout", ValueType::Int),
    key("path", ValueType::Text),
    key("motionPath", ValueType::Text),
    key("chartBuild", ValueType::Text),
    PropSpec::new("order", ValueType::Int),
    PropSpec::new("shapeId", ValueType::Int),
    key("d", ValueType::Text),
];

// Entrance and exit share these PowerPoint preset numbers.
static PRESETS: &[(u32, &str)] = &[
    (1, "appear"),
    (2, "fly"),
    (3, "blinds"),
    (4, "box"),
    (5, "checkerboard"),
    (6, "circle"),
    (8, "diamond"),
    (9, "dissolve"),
    (10, "fade"),
    (13, "plus"),
    (16, "split"),
    (20, "wedge"),
    (21, "wheel"),
    (22, "wipe"),
    (23, "zoom"),
    (11, "flash"),
    (19, "swivel"),
    (26, "bounce"),
    (30, "float"),
];
static EMPHASIS: &[(u32, &str)] = &[
    (6, "growShrink"),
    (8, "spin"),
    (26, "pulse"),
    (32, "teeter"),
    (34, "wave"),
];
static CHARTS: &[(Build, &str)] = &[
    (Build::AllAtOnce, "asWhole"),
    (Build::Series, "series"),
    (Build::Category, "category"),
    (Build::SeriesElement, "seriesEl"),
    (Build::CategoryElement, "categoryEl"),
];
static DIRECTIONS: &[(Direction, &str)] = &[
    (Direction::Up, "up"),
    (Direction::Right, "right"),
    (Direction::Down, "down"),
    (Direction::Left, "left"),
    (Direction::In, "in"),
    (Direction::Out, "out"),
    (Direction::HorizontalIn, "in"),
    (Direction::HorizontalOut, "out"),
];

fn names(class: &str) -> &'static [(u32, &'static str)] {
    match class {
        "entr" | "exit" => PRESETS,
        "emph" => EMPHASIS,
        _ => &[],
    }
}

#[cold]
fn invalid(k: &str) -> Error {
    Error::new(
        Code::InvalidValue,
        "invalid animation value or conflicting assignments",
    )
    .with_property_wire(k.to_owned())
}

pub(in crate::format::pptx) fn value(p: &Playback, index: usize) -> Option<Value<'_>> {
    let e = &p.timing;
    let id = e.effect.preset_id();
    let class = e.effect.preset_class();
    let text = |s: &'static str| Value::Text(Cow::Borrowed(s));
    let number = |n: u32| Value::Int(n.into());
    Some(match index {
        0 if class == "path" => return None,
        0 => Value::Text(Cow::Borrowed(
            names(class)
                .iter()
                .find(|x| x.0 == id)
                .map(|x| x.1)
                .unwrap_or_else(|| match &e.effect {
                    Effect::FloatIn => "float",
                    Effect::Bounce => "bounce",
                    Effect::Custom(s) => s,
                    _ => "",
                }),
        )),
        1 => text(match class {
            "entr" => "entrance",
            "emph" => "emphasis",
            "path" => "motion",
            "exit" => "exit",
            _ => return Some(Value::Text(Cow::Borrowed(class))),
        }),
        2 => number(id),
        3 => text(match e.trigger {
            Trigger::OnClick => "onClick",
            Trigger::AfterPrevious => "afterPrevious",
            Trigger::WithPrevious => "withPrevious",
        }),
        4 => number(e.duration.as_milliseconds()?),
        5 => number(e.delay),
        6 if class == "path" => text(super::motion::preset(id)?.1?),
        6 => text(
            DIRECTIONS
                .iter()
                .find(|x| Some(&x.0) == e.direction.as_ref())?
                .1,
        ),
        7 => match e.repeat? {
            Repeat::Finite(n) if n % 1000 == 0 => Value::Text(Cow::Owned((n / 1000).to_string())),
            Repeat::Indefinite => text("indefinite"),
            _ => return None,
        },
        8 => text(match e.restart? {
            Restart::Always => "always",
            Restart::Never => "never",
            Restart::WhenNotActive => "whenNotActive",
        }),
        9 if e.auto_reverse => Value::Bool(true),
        10 | 11 => {
            let n = if index == 10 {
                e.acceleration
            } else {
                e.deceleration
            }?
            .thousandths_percent();
            if n % 1000 != 0 {
                return None;
            }
            number(n / 1000)
        },
        12 if class == "path" => text(super::motion::preset(id)?.0),
        13 => Value::Text(Cow::Borrowed(p.motion_path.as_deref()?)),
        14 => text(CHARTS.iter().find(|x| Some(x.0) == p.chart_build)?.1),
        15 => number(e.order),
        16 => number(e.shape_id),
        17 if class == "path" && id == 0 => Value::Text(Cow::Borrowed(p.motion_path.as_deref()?)),
        _ => return None,
    })
}

// Keep the wire spelling for diagnostics and normalize each assignment once.
#[inline(never)]
pub(super) fn apply(p: &mut Playback, props: &Props<'_>) -> Result<()> {
    let mut values: [Option<String>; 15] = [const { None }; 15];
    let mut keys = [None; 15];
    for (k, v) in props.iter() {
        let name = k.as_str();
        let i = match name.to_ascii_lowercase().as_str() {
            "easing" => {
                for i in [10, 11] {
                    if keys[i].replace(name).is_some() {
                        return Err(invalid(name));
                    }
                    values[i] = Some(v.to_string());
                }
                continue;
            },
            "dur" => 4,
            "d" => 13,
            _ => KEYS
                .iter()
                .position(|s| s.access.set && k.eq_ignore_ascii_case(s.name))
                .ok_or_else(|| unsupported(name))?,
        };
        if keys[i].replace(name).is_some() {
            return Err(invalid(name));
        }
        let mut value = v.to_string();
        if i != 13 {
            value.make_ascii_lowercase();
        }
        values[i] = Some(value);
    }
    if let Some(effect) = values[0].as_deref()
        && let Some((name, suffix)) = effect.rsplit_once('-')
        && let Some(class) = class_name(suffix)
    {
        if values[1]
            .as_deref()
            .is_some_and(|v| class_name(v) != Some(class))
        {
            return Err(invalid(keys[0].unwrap_or("effect")));
        }
        values[0] = Some(name.to_owned());
        values[1] = Some(class.to_owned());
    }
    assign(p, &values).map_err(|(i, known)| {
        // An uneditable source preset may be the problem even when the
        // user only assigned timing. Name an actual assignment for retry.
        match keys[i] {
            Some(k) if known => invalid(k),
            Some(k) => unsupported(k),
            None => unsupported(
                props
                    .iter()
                    .next()
                    .map_or(KEYS[i].name, |(k, _)| k.as_str()),
            ),
        }
    })
}

pub(super) fn class_name(s: &str) -> Option<&'static str> {
    match s {
        "entrance" | "in" | "entr" => Some("entrance"),
        "exit" | "out" => Some("exit"),
        "emphasis" | "emph" => Some("emphasis"),
        "motion" => Some("motion"),
        _ => None,
    }
}

pub(super) fn trigger(s: &str) -> Option<Trigger> {
    Some(match s {
        "click" | "onclick" => Trigger::OnClick,
        "with" | "withprev" | "withprevious" => Trigger::WithPrevious,
        "after" | "afterprev" | "afterprevious" => Trigger::AfterPrevious,
        _ => return None,
    })
}

pub(super) fn direction_name(s: &str) -> Option<&'static str> {
    let s = match s {
        "l" => "left",
        "r" => "right",
        "u" | "top" => "up",
        "d" | "bottom" => "down",
        _ => s,
    };
    DIRECTIONS.iter().map(|x| x.1).find(|name| *name == s)
}

type Issue = (usize, bool);

#[inline(never)]
fn number(s: &str, max: u32) -> Option<u32> {
    s.parse::<u32>().ok().filter(|&n| n <= max)
}

#[inline(never)]
fn assign(p: &mut Playback, fields: &[Option<String>; 15]) -> std::result::Result<(), Issue> {
    let get = |i: usize| fields[i].as_deref();
    let bad = |i| (i, true);
    let unsupported = |i| (i, false);
    let num = |i: usize, max| {
        get(i)
            .map(|v| number(v, max).ok_or_else(|| bad(i)))
            .transpose()
    };
    let e = &mut p.timing;
    if [0, 1, 2, 6, 12, 13].iter().any(|&i| fields[i].is_some()) {
        let class = match get(1).map(|s| class_name(s).unwrap_or(s)) {
            Some("entrance") => "entr",
            Some("exit") => "exit",
            Some("emphasis") => "emph",
            Some("motion") => "path",
            Some(_) => return Err(bad(1)),
            None => e.effect.preset_class(),
        };
        let direction = get(6)
            .map(|v| direction_name(v).ok_or_else(|| bad(6)))
            .transpose()?;
        let preset = num(2, u32::MAX)?;
        if class == "path" {
            if fields[0].is_some() {
                return Err(bad(0));
            }
            if fields[12].is_none()
                && fields[13].is_none()
                && preset.is_none()
                && p.motion_path.is_none()
            {
                return Err(unsupported(1));
            }
            super::motion::apply(p, get(12), get(13), direction, preset)
                .map_err(|i| if i == 13 { bad(i) } else { unsupported(i) })?;
        } else {
            for i in [12, 13] {
                if fields[i].is_some() {
                    return Err(unsupported(i));
                }
            }
            let mut id = preset.unwrap_or(e.effect.preset_id());
            if let Some(name) = get(0) {
                let name = if name == "grow" { "growShrink" } else { name };
                id = names(class)
                    .iter()
                    .find(|x| x.1.eq_ignore_ascii_case(name))
                    .ok_or_else(|| unsupported(0))?
                    .0;
                if preset.is_some_and(|v| v != id) {
                    return Err(bad(2));
                }
            }
            if !names(class).iter().any(|x| x.0 == id) {
                return Err(unsupported(if preset.is_some() { 2 } else { 1 }));
            }
            if id != e.effect.preset_id() || class != e.effect.preset_class() {
                if id != e.effect.preset_id() {
                    e.direction = None;
                }
                p.motion_path = None;
                e.effect = Effect::from_preset_parts(class, id);
            }
            let allowed = match (e.effect.preset_class(), id) {
                ("entr" | "exit", 2 | 22) => 0..4,
                (_, 23) => 4..6,
                (_, 16) => 6..8,
                _ => 0..0,
            };
            if let Some(dir) = direction {
                e.direction = Some(
                    DIRECTIONS[allowed]
                        .iter()
                        .find(|x| x.1 == dir)
                        .ok_or_else(|| unsupported(6))?
                        .0
                        .clone(),
                );
            } else if e.direction.is_none() && !allowed.is_empty() {
                e.direction = Some(match id {
                    2 => Direction::Down,
                    22 => Direction::Right,
                    16 => Direction::HorizontalIn,
                    _ => {
                        if e.effect.preset_class() == "exit" {
                            Direction::Out
                        } else {
                            Direction::In
                        }
                    },
                });
            }
        }
    }
    let e = &mut p.timing;
    if let Some(v) = get(3) {
        e.trigger = trigger(v).ok_or_else(|| bad(3))?;
    }
    if let Some(n) = num(4, a::MAX_TIMING_MILLISECONDS)? {
        e.duration = n.into();
    }
    if let Some(n) = num(5, a::MAX_TIMING_MILLISECONDS)? {
        e.delay = n;
    }
    if let Some(v) = get(7) {
        e.repeat = Some(if v == "indefinite" {
            Repeat::Indefinite
        } else {
            let n = num(7, a::MAX_TIMING_MILLISECONDS / 1000)?.unwrap_or(0);
            if n == 0 {
                return Err(bad(7));
            }
            Repeat::Finite(n * 1000)
        });
    }
    if let Some(v) = get(8) {
        e.restart = Some(match v {
            "always" => Restart::Always,
            "never" => Restart::Never,
            "whennotactive" => Restart::WhenNotActive,
            _ => return Err(bad(8)),
        });
    }
    if let Some(v) = get(9) {
        e.auto_reverse = match v {
            "true" | "1" | "yes" | "on" => true,
            "false" | "0" | "no" | "off" => false,
            _ => return Err(bad(9)),
        };
    }
    for (i, slot) in [(10, &mut e.acceleration), (11, &mut e.deceleration)] {
        if let Some(n) = num(i, 100)? {
            *slot = Some(a::MotionFraction::new(n * 1000).map_err(|_| bad(i))?);
        }
    }
    if e.acceleration.map_or(0, |v| v.thousandths_percent())
        + e.deceleration.map_or(0, |v| v.thousandths_percent())
        > 100000
    {
        return Err(bad(if fields[11].is_some() { 11 } else { 10 }));
    }
    if let Some(v) = get(14) {
        if p.chart_build.is_none() {
            return Err(unsupported(14));
        }

        let mode = CHARTS
            .iter()
            .find(|x| x.1.eq_ignore_ascii_case(v.strip_prefix("by").unwrap_or(v)))
            .ok_or_else(|| bad(14))?
            .0;
        if Some(mode) != p.chart_build {
            return Err(unsupported(14));
        }
    }
    Ok(())
}
