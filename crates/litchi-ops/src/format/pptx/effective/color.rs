//! Resolve scheme aliases before applying DrawingML colour transforms.
use crate::value::{Base, Color, Scheme, TransformKind};
use litchi_core::RGBColor;
use litchi_drawingml::theme::{Slot, Theme};
use litchi_pptx::presentation_properties::metadata::color_map;

pub(super) fn resolve(
    color: &Color,
    theme: Option<&Theme>,
    map: Option<color_map::Map>,
) -> Option<Color> {
    let mut alpha = 255;
    let mut rgb = match color.base() {
        Base::Rgb(v) => {
            alpha = v.alpha();
            RGBColor::new(v.red(), v.green(), v.blue())
        },
        Base::Scheme(scheme) => {
            let palette = &theme?.colors;
            let token = scheme.drawing_token();
            let slot = color_map::Slot::ALL
                .into_iter()
                .find(|s| s.as_str() == token);
            let v = if let (Some(map), Some(s)) = (map, slot) {
                map.resolve(palette, s)
            } else {
                palette.color(match scheme {
                    Scheme::Text1 => Slot::Dark1,
                    Scheme::Text2 => Slot::Dark2,
                    Scheme::Background1 => Slot::Light1,
                    Scheme::Background2 => Slot::Light2,
                    _ => Slot::from_token(token)?,
                })
            }?
            .effective_rgb()?;
            RGBColor::new(v.red(), v.green(), v.blue())
        },
        _ => return None,
    };
    for t in color.transforms() {
        let ratio = f64::from(t.value()) / 100_000.;
        match t.kind() {
            TransformKind::Alpha => alpha = (ratio * 255.).round() as u8,
            TransformKind::Tint | TransformKind::Shade => {
                let to = if t.kind() == TransformKind::Tint {
                    255.
                } else {
                    0.
                };
                let channel = |v| (to + (f64::from(v) - to) * ratio).round() as u8;
                rgb = RGBColor::new(channel(rgb.r), channel(rgb.g), channel(rgb.b));
            },
            kind => {
                let mut scale = [1.; 3];
                let mut offset = [0.; 3];
                match kind {
                    TransformKind::LumMod => scale[2] = ratio,
                    TransformKind::LumOff => offset[2] = ratio,
                    TransformKind::SatMod => scale[1] = ratio,
                    TransformKind::SatOff => offset[1] = ratio,
                    TransformKind::HueMod => scale[0] = ratio,
                    TransformKind::HueOff => offset[0] = f64::from(t.value()) / 21_600_000.,
                    _ => return None,
                }
                rgb = litchi_pptx::authoring::adjust_hsl(rgb, scale, offset);
            },
        }
    }
    Some(Color::rgba(rgb.r, rgb.g, rgb.b, alpha))
}
