//! The direct paint of a slide, layout or master.
use crate::format::chart::formatting;
use crate::format::presentation_values::color_with_alpha;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{ColorContext, Scalar};
use crate::{Code, Error, Result};
use litchi_drawingml::chart::edit::formatting::Color;
use litchi_pptx::backgrounds::{BackgroundColor, GradientStop, PictureStyle, SlideBackground};

fn color(value: Color) -> Option<BackgroundColor> {
    Some(match value {
        Color::Scheme(litchi_drawingml::color::Scheme::Placeholder) => return None,
        Color::Rgb(value) => BackgroundColor::Rgb(value.into()),
        Color::Scheme(value) => BackgroundColor::Scheme(value),
    })
}

fn invalid() -> Error {
    Error::new(
        Code::InvalidValue,
        "use a color, a linear gradient like FF0000-0000FF-45, image:SOURCE or none",
    )
    .with_property_wire("background")
}

fn parse(
    value: Option<Scalar<'_>>,
    limits: &SemanticLimits,
    svg: &mut Option<Vec<u8>>,
) -> Result<SlideBackground> {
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
        if litchi_ooxml_common::picture::svg_type(&bytes).is_some() {
            *svg = Some(bytes);
            return Ok(SlideBackground::picture(
                litchi_ooxml_common::picture::TRANSPARENT_PNG.to_vec(),
                litchi_pptx::ImageFormat::Png,
                PictureStyle::Stretch,
            ));
        }
        let format = litchi_pptx::ImageFormat::detect_from_bytes(&bytes).ok_or_else(|| {
            Error::new(
                Code::InvalidValue,
                "use a recognized image or well-formed SVG without a DTD",
            )
            .with_property_wire("background")
        })?;
        return Ok(SlideBackground::picture(
            bytes,
            format,
            PictureStyle::Stretch,
        ));
    }
    paint(text).ok_or_else(|| {
        let value = text
            .split_once(':')
            .filter(|(kind, _)| kind.eq_ignore_ascii_case("gradient"))
            .map_or(text, |(_, value)| value);
        if ["noFill", "image", "phClr"]
            .iter()
            .any(|v| value.eq_ignore_ascii_case(v))
            || value.split_once(':').is_some_and(|(kind, _)| {
                kind.eq_ignore_ascii_case("radial") || kind.eq_ignore_ascii_case("path")
            })
        {
            Error::new(
                Code::UnsupportedProperty,
                "use a solid color, a linear background gradient, image:SOURCE or none",
            )
        } else if value.contains(['-', ';', ',']) && super::style::alpha_stop(value) {
            Error::new(
                Code::UnsupportedProperty,
                "background gradients take opaque colors",
            )
        } else if transformed(value)
            || value
                .split([';', ',', '-'])
                .take(259)
                .any(|stop| transformed(stop.split_once('@').map_or(stop, |(color, _)| color)))
        {
            Error::new(
                Code::UnsupportedProperty,
                "background color transforms are not editable",
            )
        } else {
            invalid()
        }
    })
}

fn transformed(text: &str) -> bool {
    crate::value::Color::parse(text.trim(), ColorContext::Drawing)
        .is_ok_and(|c| !c.transforms().is_empty())
}

pub(in crate::format) fn paint(text: &str) -> Option<SlideBackground> {
    if ["none", "clear", "transparent"]
        .iter()
        .any(|s| s.eq_ignore_ascii_case(text))
    {
        return Some(SlideBackground::None);
    }
    if let Some(c) = formatting::color(text) {
        return Some(SlideBackground::solid(color(c)?));
    }
    let text = text.strip_suffix(";scaled=0").unwrap_or(text);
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
        stops.push(GradientStop::new(f64::from(pos) / 100_000., color(c)?).ok()?);
    }
    SlideBackground::linear_gradient(f64::from(angle), stops).ok()
}

use litchi_pptx::opened::BackgroundEdit;

/// Placement requires a picture. Drop incompatible placement before
/// opacity, which can still be applied to a solid fill on retry.
pub(super) fn edit_error(edit: &BackgroundEdit, source: litchi_pptx::Error) -> Error {
    let err = super::write::native_error(source);
    if err.code() != Code::UnsupportedProperty {
        return err;
    }
    err.with_property_wire(if edit.mode.is_some() {
        "background.mode"
    } else if edit.scale.is_some() {
        "background.scale"
    } else if edit.alpha.is_some() {
        "background.alpha"
    } else {
        "background"
    })
}

pub(super) fn assign(
    edit: &mut Option<BackgroundEdit>,
    key: &str,
    value: Option<Scalar<'_>>,
    limits: &SemanticLimits,
) -> Result<()> {
    let edit = edit.get_or_insert_default();
    match (key, value) {
        ("background.mode", Some(Scalar::Text(mode))) => {
            edit.mode = Some(if mode.eq_ignore_ascii_case("stretch") {
                PictureStyle::Stretch
            } else if mode.eq_ignore_ascii_case("tile") {
                PictureStyle::Tile
            } else if mode.eq_ignore_ascii_case("center") {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "centered background pictures are not supported",
                ));
            } else {
                return Err(Error::new(Code::InvalidValue, "expected stretch or tile")
                    .with_property_wire("background.mode"));
            });
        },
        ("background.scale", Some(Scalar::Int(n))) => edit.scale = Some(n as u16),
        ("background.alpha", Some(Scalar::Int(n))) if edit.alpha.is_none() => {
            edit.alpha = Some(n as u32 * 1000)
        },
        ("background", v) => {
            if let Some(Scalar::Text(text)) = v
                && let Some(([r, g, b], alpha)) = color_with_alpha(text)
            {
                if edit.alpha.is_some() {
                    return Err(invalid());
                }
                edit.alpha = Some(u32::from(alpha) * 100_000 / 255);
                let rgb = litchi_drawingml::color::Rgb::new(r, g, b);
                edit.paint = color(Color::Rgb(rgb)).map(SlideBackground::solid);
            } else {
                edit.paint = Some(parse(v, limits, &mut edit.svg)?);
                edit.unscaled = matches!(v, Some(Scalar::Text(s)) if s.trim().ends_with(";scaled=0"))
                    && matches!(edit.paint, Some(SlideBackground::Gradient { .. }));
            }
        },
        _ => return Err(invalid()),
    }
    Ok(())
}

#[derive(Default)]
pub(super) struct Background {
    pub(super) direct: bool,
    pub(super) paint: Option<String>,
    pub(super) mode: Option<&'static str>,
    pub(super) scale: Option<i64>,
    pub(super) alpha: Option<i64>,
}

impl Background {
    /// A replay can only set a self-contained paint. Never interpret an
    /// embedded image marker as a file name or load the image for a warning.
    pub(super) fn prepare_dump(&mut self) -> bool {
        if !self.direct
            || self
                .paint
                .as_deref()
                .is_some_and(|s| color_with_alpha(s).is_some() || paint(s).is_some())
        {
            return false;
        }
        self.paint = None;
        true
    }

    pub(super) fn value(&self, index: usize) -> Option<crate::node::Value<'static>> {
        use crate::node::Value;
        match index {
            0 => Some(Value::Text(std::borrow::Cow::Owned(self.paint.clone()?))),
            1 => Some(Value::Text(std::borrow::Cow::Borrowed(self.mode?))),
            2 => self.scale.map(Value::Int),
            3 => self.alpha.map(Value::Int),
            _ => None,
        }
    }
}
