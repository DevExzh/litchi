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
            settings.advance_time =
                Some(u32::try_from(ms).map_err(|_| {
                    Error::new(Code::OutOfRange, "invalid slide delay in milliseconds")
                })?)
        },
        (Setting::Transition, Scalar::Text(s)) => {
            settings.transition = Some(
                if s.eq_ignore_ascii_case("false") {
                    "none"
                } else {
                    s
                }
                .to_owned(),
            )
        },
        (Setting::Background, Scalar::Text(s)) => {
            settings.background = Some(if s.eq_ignore_ascii_case("none") {
                None
            } else {
                Some(super::write::rgb(
                    Color::parse(s, ColorContext::Drawing)
                        .map_err(|_| Error::new(Code::InvalidValue, "invalid slide background"))?,
                )?)
            })
        },
        _ => unreachable!("slide property type"),
    }
    if settings.advance_click == Some(true) && settings.advance_time.is_some_and(|ms| ms > 0) {
        return Err(Error::new(
            Code::InvalidArgument,
            "ODP slides advance manually or after a delay",
        ));
    }
    Ok(())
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
