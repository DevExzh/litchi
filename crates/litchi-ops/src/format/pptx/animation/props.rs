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
        _ => return None,
    })
}

pub(super) fn apply(p: &mut Playback, props: &Props<'_>) -> Result<()> {
    let mut fields = [None; 15];
    for (k, v) in props.iter() {
        let i = match k.as_str().to_ascii_lowercase().as_str() {
            "dur" => 4,
            "d" => 13,
            _ => KEYS
                .iter()
                .position(|s| s.access.set && k.eq_ignore_ascii_case(s.name))
                .ok_or_else(|| unsupported(k.as_str()))?,
        };
        if fields[i].replace((k.as_str(), v)).is_some() {
            return Err(invalid(k.as_str()));
        }
    }
    let get = |i: usize| fields[i].map(|(_, v)| v.to_string());
    let key = |i: usize| fields[i].map_or(KEYS[i].name, |(k, _)| k);
    let num = |i: usize, max: u32| {
        get(i)
            .map(|s| {
                s.parse::<u32>()
                    .ok()
                    .filter(|&v| v <= max)
                    .ok_or_else(|| invalid(key(i)))
            })
            .transpose()
    };
    let e = &mut p.timing;
    let class = match get(1).as_deref().map(str::to_ascii_lowercase).as_deref() {
        Some("entrance") => "entr",
        Some("exit") => "exit",
        Some("emphasis") => "emph",
        Some("motion") => "path",
        Some(_) => return Err(invalid(key(1))),
        None => e.effect.preset_class(),
    };
    let direction = get(6).map(|s| match s.to_ascii_lowercase().as_str() {
        "l" => "left".into(),
        "r" => "right".into(),
        "u" | "top" => "up".into(),
        "d" | "bottom" => "down".into(),
        _ => s.to_ascii_lowercase(),
    });
    if direction
        .as_deref()
        .is_some_and(|d| !DIRECTIONS.iter().any(|x| x.1 == d))
    {
        return Err(invalid(key(6)));
    }
    let preset = num(2, u32::MAX)?;
    if class == "path" {
        if fields[0].is_some() {
            return Err(invalid(key(0)));
        }
        if fields[12].is_none()
            && fields[13].is_none()
            && preset.is_none()
            && p.motion_path.is_none()
        {
            return Err(unsupported(key(1)));
        }
        super::motion::apply(p, get(12), get(13), direction, preset).map_err(|i| {
            if i == 13 {
                invalid(key(i))
            } else {
                unsupported(key(i))
            }
        })?;
    } else {
        for i in [12, 13] {
            if fields[i].is_some() {
                return Err(unsupported(key(i)));
            }
        }
        let mut id = preset.unwrap_or(e.effect.preset_id());
        if let Some(name) = get(0) {
            let name = if name.eq_ignore_ascii_case("grow") {
                "growShrink"
            } else {
                &name
            };
            id = names(class)
                .iter()
                .find(|x| x.1.eq_ignore_ascii_case(name))
                .ok_or_else(|| unsupported(key(0)))?
                .0;
            if preset.is_some_and(|v| v != id) {
                return Err(invalid(key(2)));
            }
        }
        if !names(class).iter().any(|x| x.0 == id) {
            return Err(unsupported(key(if preset.is_some() { 2 } else { 1 })));
        }
        if id != e.effect.preset_id() || class != e.effect.preset_class() {
            e.direction = None;
            p.motion_path = None;
            e.effect = match class {
                "exit" => Effect::Custom(format!("exit:{id}")),
                "emph" if matches!(id, 6 | 8) => Effect::from_preset_id(id),
                "emph" => Effect::Custom(format!("emph:{id}")),
                _ => match id {
                    1 | 2 | 10 | 16 | 22 | 23 => Effect::from_preset_id(id),
                    _ => Effect::Custom(format!("entr:{id}")),
                },
            };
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
                    .ok_or_else(|| unsupported(key(6)))?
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
    let e = &mut p.timing;
    if let Some(v) = get(3) {
        e.trigger = match v.to_ascii_lowercase().as_str() {
            "onclick" => Trigger::OnClick,
            "withprevious" => Trigger::WithPrevious,
            "afterprevious" => Trigger::AfterPrevious,
            _ => return Err(invalid(key(3))),
        };
    }
    if let Some(n) = num(4, a::MAX_TIMING_MILLISECONDS)? {
        if n == 0 {
            return Err(invalid(key(4)));
        }
        e.duration = n.into();
    }
    if let Some(n) = num(5, a::MAX_TIMING_MILLISECONDS)? {
        e.delay = n;
    }
    if let Some(v) = get(7) {
        e.repeat = Some(if v.eq_ignore_ascii_case("indefinite") {
            Repeat::Indefinite
        } else {
            let n = num(7, a::MAX_TIMING_MILLISECONDS / 1000)?.unwrap_or(0);
            if n == 0 {
                return Err(invalid(key(7)));
            }
            Repeat::Finite(n * 1000)
        });
    }
    if let Some(v) = get(8) {
        e.restart = Some(match v.to_ascii_lowercase().as_str() {
            "always" => Restart::Always,
            "never" => Restart::Never,
            "whennotactive" => Restart::WhenNotActive,
            _ => return Err(invalid(key(8))),
        });
    }
    if let Some(v) = get(9) {
        e.auto_reverse = match v.to_ascii_lowercase().as_str() {
            "true" | "1" => true,
            "false" | "0" => false,
            _ => return Err(invalid(key(9))),
        };
    }
    for (i, slot) in [(10, &mut e.acceleration), (11, &mut e.deceleration)] {
        if let Some(n) = num(i, 100)? {
            *slot = Some(a::MotionFraction::new(n * 1000)?);
        }
    }
    if e.acceleration.map_or(0, |v| v.thousandths_percent())
        + e.deceleration.map_or(0, |v| v.thousandths_percent())
        > 100000
    {
        return Err(invalid(key(if fields[11].is_some() { 11 } else { 10 })));
    }
    if let Some(v) = get(14) {
        if p.chart_build.is_none() {
            return Err(unsupported(key(14)));
        }
        let v = v.to_ascii_lowercase();
        p.chart_build = Some(
            CHARTS
                .iter()
                .find(|x| x.1.eq_ignore_ascii_case(v.strip_prefix("by").unwrap_or(&v)))
                .ok_or_else(|| invalid(key(14)))?
                .0,
        );
    }
    Ok(())
}
