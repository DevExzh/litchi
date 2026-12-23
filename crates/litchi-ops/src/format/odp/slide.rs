//! Projection and admission of slide settings.
use super::{Odp, registry::Setter};
use crate::{
    Code, Error, Result,
    node::{Value, spec::PropSpec},
    value::{Color, ColorContext, Scalar, ValueType},
};
use litchi_odp::scene::{Object, Page, PageSettings};
use std::borrow::Cow;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Setting {
    Hidden,
    Background,
    Transition,
    Time,
    Click,
}

pub(super) static SETTINGS: &[(Setter, PropSpec)] = &[
    (
        Setter::Page(Setting::Hidden),
        PropSpec::new("hidden", ValueType::Bool),
    ),
    (
        Setter::Page(Setting::Background),
        PropSpec::new("background", ValueType::Text),
    ),
    (
        Setter::Page(Setting::Transition),
        PropSpec::new("transition", ValueType::Text),
    ),
    (
        Setter::Page(Setting::Time),
        PropSpec::new("advanceTime", ValueType::Int),
    ),
    (
        Setter::Page(Setting::Click),
        PropSpec::new("advanceClick", ValueType::Bool),
    ),
];

pub(super) fn stage(
    settings: &mut PageSettings,
    setting: Setting,
    value: Scalar<'_>,
) -> Result<()> {
    match (setting, value) {
        (Setting::Hidden, Scalar::Bool(b)) => settings.hidden = Some(b),
        (Setting::Click, Scalar::Bool(b)) => settings.advance_click = Some(b),
        (Setting::Time, Scalar::Int(ms)) => {
            settings.advance_time = Some(u32::try_from(ms).map_err(|_| {
                Error::new(Code::InvalidValue, "invalid slide delay in milliseconds")
            })?)
        },
        (Setting::Transition, Scalar::Text(s)) => {
            settings.set_transition(s).map_err(|reason| {
                Error::new(
                    if other_transition(s) {
                        Code::UnsupportedProperty
                    } else {
                        Code::InvalidValue
                    },
                    reason,
                )
            })?;
        },
        (Setting::Background, Scalar::Text(s)) => {
            settings.background = Some(if s.eq_ignore_ascii_case("none") {
                None
            } else {
                let rgb = match Color::parse(s, ColorContext::Drawing) {
                    Ok(color) => super::write::rgb(color).ok(),
                    Err(_) if other_background(s) => None,
                    Err(_) => {
                        return Err(Error::new(Code::InvalidValue, "invalid slide background"));
                    },
                };
                Some(rgb.ok_or_else(|| {
                    Error::new(
                        Code::UnsupportedProperty,
                        "ODP backgrounds require an opaque colour or none",
                    )
                })?)
            })
        },
        _ => unreachable!("slide property type"),
    }
    if settings.advance_click == Some(true) && settings.advance_time.is_some_and(|ms| ms > 0) {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "ODP slides advance manually or after a delay",
        ));
    }
    Ok(())
}

// Valid OfficeCLI forms that a solid ODP fill cannot express.
#[cold]
pub(super) fn other_background(s: &str) -> bool {
    let s = s.trim().to_ascii_lowercase();
    if matches!(s.as_str(), "transparent" | "clear")
        || s.strip_prefix("image:")
            .is_some_and(|path| !path.is_empty())
    {
        return true;
    }
    let mut parts = s
        .trim_start_matches("linear;")
        .trim_start_matches("radial:")
        .trim_start_matches("path:")
        .split(['-', ';']);
    let color = |v: &str| Color::parse(v, ColorContext::Drawing).is_ok();
    parts.next().is_some_and(color)
        && parts.next().is_some_and(color)
        && parts.all(|v| {
            matches!(v, "tl" | "tr" | "bl" | "br" | "center")
                || color(v)
                || v.parse::<f64>().is_ok_and(f64::is_finite)
        })
}

#[cold]
fn other_transition(s: &str) -> bool {
    let mut parts = s.trim().split('-');
    let name = parts.next().unwrap_or("");
    const OTHER: &str = "morph cube cut circle diamond plus newsflash random wedge uncover wheel clock zoom blinds venetian checker checkerboard bars randombar strips diagonal flash honeycomb vortex switch flip ripple glitter prism rotate orbit doors window shred ferris flythrough warp gallery conveyor pan reveal box fallover drape curtains wind prestige fracture crush peeloff pagecurldouble pagecurlsingle airplane origami";
    if OTHER
        .split_ascii_whitespace()
        .any(|effect| name.eq_ignore_ascii_case(effect))
    {
        return true;
    }
    let Some((base, speed)) = s.rsplit_once('-') else {
        return false;
    };
    (matches!(speed, "fast" | "slow" | "medium") || speed.parse::<u32>().is_ok())
        && PageSettings::default().set_transition(base).is_ok()
}

fn append_text(out: &mut String, objects: &[Object]) {
    for obj in objects {
        if let Some(story) = obj.story() {
            let text = story.text();
            if !text.is_empty() {
                if !out.is_empty() {
                    out.push('\n');
                }
                out.push_str(&text);
            }
        }
        append_text(out, obj.children());
    }
}

pub(super) fn text(page: &Page) -> String {
    let mut out = String::new();
    append_text(&mut out, page.objects());
    out
}

pub(super) fn read(
    file: &Odp,
    page: &Page,
    cache: &std::cell::OnceCell<Option<PageSettings>>,
    index: usize,
) -> Option<Value<'static>> {
    let text = |s| Some(Value::Text(Cow::Owned(s)));
    let start = super::spec::SLIDE_PROPS.len();
    let Setter::Page(setting) = SETTINGS.get(index.checked_sub(start)?)?.0 else {
        return None;
    };
    let settings = cache
        .get_or_init(|| {
            Some(file.scene().ok()?.page_settings(
                file.content_xml().ok()?,
                file.automatic_styles().ok()?,
                page,
            ))
        })
        .as_ref()?;
    match setting {
        Setting::Hidden => Some(Value::Bool(settings.hidden?)),
        Setting::Click => Some(Value::Bool(settings.advance_click?)),
        Setting::Time => Some(Value::Int(settings.advance_time?.into())),
        Setting::Transition => text(settings.transition.clone()?),
        Setting::Background => text(settings.background?.map_or_else(
            || "none".into(),
            |rgb| rgb.to_hex_string().to_ascii_uppercase(),
        )),
    }
}
