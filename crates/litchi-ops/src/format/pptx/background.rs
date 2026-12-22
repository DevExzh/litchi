//! The direct paint of a slide, layout or master.
use crate::format::chart::formatting;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, Error, Result};
use litchi_drawingml::chart::edit::formatting::Color;
use litchi_pptx::backgrounds::{BackgroundColor, GradientStop, PictureStyle, SlideBackground};

fn color(value: Color) -> BackgroundColor {
    match value {
        Color::Rgb(value) => BackgroundColor::Rgb(value.into()),
        Color::Scheme(value) => BackgroundColor::Scheme(value),
    }
}

fn invalid() -> Error {
    Error::new(
        Code::InvalidValue,
        "use a color, a linear gradient like FF0000-0000FF-45, image:SOURCE or none",
    )
    .with_property_wire("background")
}

pub(super) fn parse(value: Option<Scalar<'_>>, limits: &SemanticLimits) -> Result<SlideBackground> {
    let Some(Scalar::Text(text)) = value else {
        return Ok(SlideBackground::None);
    };
    super::structure::bound(
        LimitKind::StagedBytes,
        text.len(),
        limits.max_staged_bytes(),
    )?;
    let text = text.trim();
    if let Some(src) = text
        .strip_prefix("image:")
        .or_else(|| text.starts_with("data:").then_some(text))
    {
        let bytes = super::picture::read_source(src, limits.max_staged_bytes())?;
        let format = litchi_pptx::ImageFormat::detect_from_bytes(&bytes).ok_or_else(invalid)?;
        return Ok(SlideBackground::picture(
            bytes,
            format,
            PictureStyle::Stretch,
        ));
    }
    paint(text).ok_or_else(invalid)
}

pub(super) fn paint(text: &str) -> Option<SlideBackground> {
    if ["none", "clear", "transparent"]
        .iter()
        .any(|s| s.eq_ignore_ascii_case(text))
    {
        return Some(SlideBackground::None);
    }
    if let Some(c) = formatting::color(text) {
        return Some(SlideBackground::solid(color(c)));
    }
    let text = text.strip_prefix("gradient:").unwrap_or(text);
    let normalized;
    let text = if let Some((stops, a)) = text.rsplit_once('-')
        && stops.contains('-')
        && a.len() == 3
        && a.parse::<u16>().is_ok()
    {
        normalized = format!("{stops}-angle={a}");
        &normalized
    } else {
        text
    };
    let (colors, positions, angle) = super::style::gradient(text)?;
    let last = colors.len() - 1;
    let mut stops = Vec::with_capacity(colors.len());
    for (i, c) in colors.into_iter().enumerate() {
        let pos = positions
            .get(i)
            .copied()
            .unwrap_or((i * 100_000 / last) as u32);
        stops.push(GradientStop::new(f64::from(pos) / 100_000., color(c)).ok()?);
    }
    SlideBackground::linear_gradient(f64::from(angle), stops).ok()
}
