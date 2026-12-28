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

// Classify paint without loading a picture or editing any owner.
#[cold]
pub(super) fn other_background(s: &str) -> bool {
    let s = s.trim();
    #[cfg(feature = "pptx")]
    if crate::format::pptx::background::paint(s).is_some() {
        return true;
    }
    let s = s.to_ascii_lowercase();
    if matches!(s.as_str(), "transparent" | "clear")
        || s.strip_prefix("image:")
            .is_some_and(|path| !path.is_empty())
        || s.starts_with("data:")
            && s.split_once(";base64,")
                .is_some_and(|(_, bytes)| !bytes.is_empty())
    {
        return true;
    }
    // OfficeCLI can specify positions on only some stops. The PowerPoint
    // writer requires either all positions or none.
    let s = s.strip_prefix("gradient:").unwrap_or(&s);
    let s = s.strip_suffix(";scaled=0").unwrap_or(s);
    let mut parts = s
        .trim_start_matches("radial:")
        .trim_start_matches("path:")
        .split(['-', ';', ','])
        .map(str::trim);
    let first = match parts.next() {
        Some("linear") => parts.next(),
        other => other,
    };
    if !first.is_some_and(stop) || !parts.next().is_some_and(stop) {
        return false;
    }
    while let Some(v) = parts.next() {
        if !stop(v) {
            return parts.next().is_none()
                && (matches!(v, "tl" | "tr" | "bl" | "br" | "center")
                    || v.strip_prefix("angle=")
                        .unwrap_or(v)
                        .trim_end_matches("deg")
                        .parse::<u16>()
                        .is_ok());
        }
    }
    true
}

fn stop(s: &str) -> bool {
    let color = if let Some((color, pos)) = s.split_once('@') {
        if !pos
            .strip_suffix('%')
            .unwrap_or(pos)
            .trim()
            .parse::<f64>()
            .is_ok_and(|p| (0.0..=100.0).contains(&p))
        {
            return false;
        }
        color.trim()
    } else {
        s
    };
    Color::parse(color, ColorContext::Drawing).is_ok()
}

#[cfg(feature = "pptx")]
#[cold]
fn other_transition(s: &str) -> bool {
    match crate::format::pptx::write::transition::parse(s) {
        Ok(_) => true,
        // The PowerPoint parser recognises cube but cannot write it.
        Err(e) => e.code() == Code::UnsupportedCapability,
    }
}

#[cfg(not(feature = "pptx"))]
use crate::format::slide_transition::recognised as other_transition;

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

pub(super) fn layout(file: &Odp, value: &str, replay: bool) -> Result<String> {
    // A versioned dump carries the source's identifier, even if another
    // layout has that display name. Only replay may declare missing layouts.
    if replay && litchi_odp::layout::Layout::new(value).is_ok() {
        return Ok(value.to_owned());
    }
    if value.eq_ignore_ascii_case("blank") {
        return Ok(String::new());
    }
    if value.trim().is_empty() {
        return Err(Error::new(Code::InvalidValue, "empty slide layout name"));
    }
    let layouts = file.layouts()?;
    if layouts.iter().any(|l| l.name == value) {
        return Ok(value.to_owned());
    }
    if let Ok(position) = value.parse::<usize>()
        && let Some(layout) = position.checked_sub(1).and_then(|i| layouts.get(i))
    {
        return Ok(layout.name.clone());
    }
    for display in [false, true] {
        let mut matches = layouts.iter().filter(|l| {
            let candidate = if display {
                l.display_name.as_deref()
            } else {
                Some(l.name.as_str())
            };
            candidate.is_some_and(|s| s.eq_ignore_ascii_case(value))
        });
        if let Some(found) = matches.next() {
            if matches.next().is_some() {
                return Err(Error::new(
                    Code::InvalidValue,
                    "ambiguous slide layout name",
                ));
            }
            return Ok(found.name.clone());
        }
    }
    if file
        .scene()?
        .pages()
        .iter()
        .any(|page| page.layout() == Some(value))
    {
        return Ok(value.to_owned());
    }
    Err(Error::new(
        Code::UnsupportedProperty,
        "the requested layout is unavailable in this presentation",
    ))
}
