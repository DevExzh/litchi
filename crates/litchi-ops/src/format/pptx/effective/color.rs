//! Resolve DrawingML colours before the local display projection drops
//! transforms which have no OfficeCLI spelling.
use crate::value::{Color, Rgba};
use litchi_core::RGBColor;
use litchi_drawingml::color::{Base, Rgb, Scheme, Transform, Value};
use litchi_drawingml::theme::{Palette, Slot};
use litchi_pptx::presentation_properties::metadata::color_map;

fn mix(value: u8, ratio: f64, white: bool) -> u8 {
    let x = f64::from(value) / 255.;
    let linear = if x <= 0.04045 {
        x / 12.92
    } else {
        ((x + 0.055) / 1.055).powf(2.4)
    };
    let result = if white {
        1. - (1. - linear) * ratio
    } else {
        linear * ratio
    };
    let srgb = if result <= 0.0031308 {
        result * 12.92
    } else {
        1.055 * result.powf(1. / 2.4) - 0.055
    };
    (srgb * 255.).round() as u8
}

pub(super) fn resolve(
    value: &Value,
    colors: Option<&Palette>,
    map: Option<color_map::Map>,
) -> Option<Color> {
    let scheme = |scheme: Scheme| {
        let palette = colors?;
        let token = scheme.token();
        let slot = color_map::Slot::ALL
            .into_iter()
            .find(|s| s.as_str() == token);
        if let (Some(map), Some(s)) = (map, slot) {
            map.resolve(palette, s)
        } else {
            palette.color(match scheme {
                Scheme::Text => Slot::Dark1,
                Scheme::Text2 => Slot::Dark2,
                Scheme::Background => Slot::Light1,
                Scheme::Background2 => Slot::Light2,
                _ => Slot::from_token(token)?,
            })
        }?
        .effective_rgb()
    };
    let preset = |name: &str| {
        let c = Rgba::preset(name)?;
        Some(Rgb::new(c.red(), c.green(), c.blue()))
    };
    let decoded;
    let value = if let Value::Unknown(fragment) = value {
        decoded = fragment.display_color()?;
        &decoded
    } else {
        value
    };
    let mut transforms = &[][..];
    let base = match value {
        Value::Rgb(v) => *v,
        Value::Scheme(s) => scheme(*s)?,
        Value::System(s) => s.last_rgb()?,
        Value::Preset(s) => preset(s.token())?,
        Value::Transformed(t) => {
            transforms = t.transforms();
            match t.base() {
                Base::Rgb(v) => *v,
                Base::Scheme(s) => scheme(*s)?,
                Base::System(s) => s.last_rgb()?,
                Base::Preset(s) => preset(s.token())?,
                _ => return None,
            }
        },
        _ => return None,
    };
    let mut alpha = 255;
    let mut rgb = RGBColor::new(base.red(), base.green(), base.blue());
    for t in transforms {
        let mut scale = [1.; 3];
        let mut offset = [0.; 3];
        match *t {
            Transform::Alpha(v) => {
                alpha = (f64::from(v.value()) * 255. / 100_000.).round() as u8;
                continue;
            },
            Transform::Shade(v) | Transform::Tint(v) => {
                let channel = |x| {
                    mix(
                        x,
                        f64::from(v.value()) / 100_000.,
                        matches!(t, Transform::Tint(_)),
                    )
                };
                rgb = RGBColor::new(channel(rgb.r), channel(rgb.g), channel(rgb.b));
                continue;
            },
            Transform::LumMod(v) => scale[2] = f64::from(v.value()) / 100_000.,
            Transform::LumOff(v) => offset[2] = f64::from(v.value()) / 100_000.,
            Transform::Lum(v) => {
                scale[2] = 0.;
                offset[2] = f64::from(v.value()) / 100_000.;
            },
            Transform::SatMod(v) => scale[1] = f64::from(v.value()) / 100_000.,
            Transform::SatOff(v) => offset[1] = f64::from(v.value()) / 100_000.,
            Transform::HueMod(v) => scale[0] = f64::from(v.value()) / 100_000.,
            Transform::HueOff(v) => offset[0] = f64::from(v.value()) / 21_600_000.,
            Transform::Hue(v) => {
                scale[0] = 0.;
                offset[0] = f64::from(v.value()) / 21_600_000.;
            },
            _ => return None,
        }
        rgb = litchi_pptx::authoring::adjust_hsl(rgb, scale, offset);
    }
    Some(Color::rgba(rgb.r, rgb.g, rgb.b, alpha))
}
