//! Word theme slots and HSL luminance transforms.
use crate::color::Theme as Key;
use crate::compose::read::theme::ThemeFonts;
use crate::properties::{Color, HexColor};
use litchi_drawingml::theme::{Palette, Slot, codec};

pub(super) struct Theme {
    pub(super) fonts: ThemeFonts,
    palette: Option<Palette>,
}

impl Theme {
    pub(super) fn new(xml: Option<&[u8]>, settings: Option<&[u8]>) -> Self {
        let fonts = xml
            .map(|x| ThemeFonts::read(x, settings))
            .unwrap_or_default();
        let palette = xml
            .and_then(|x| codec::read(x, codec::Limits::DEFAULT).ok())
            .map(|t| t.colors);
        Self { fonts, palette }
    }

    pub(super) fn color(&self, color: Color) -> HexColor {
        let slot = match color.theme {
            Some(Key::Text1 | Key::Dark1) => Slot::Dark1,
            Some(Key::Text2 | Key::Dark2) => Slot::Dark2,
            Some(Key::Background1 | Key::Light1) => Slot::Light1,
            Some(Key::Background2 | Key::Light2) => Slot::Light2,
            Some(Key::Hyperlink) => Slot::Hyperlink,
            Some(Key::FollowedHyperlink) => Slot::FollowedHyperlink,
            Some(key) => match Slot::from_token(key.as_str()) {
                Some(slot) => slot,
                None => return color.value,
            },
            None => return color.value,
        };
        let Some(rgb) = self
            .palette
            .as_ref()
            .and_then(|p| p.color(slot)?.effective_rgb())
        else {
            return color.value;
        };
        let channels = [rgb.red(), rgb.green(), rgb.blue()];
        let Some(factor) = color.theme_tint.or(color.theme_shade) else {
            return HexColor::Rgb(channels);
        };
        // With hue and saturation fixed, scale the channel distances from
        // the old luminance by the change in available chroma.
        let [r, g, b] = channels.map(f64::from);
        let l = (r.min(g).min(b) + r.max(g).max(b)) * 0.5;
        let scale = f64::from(factor) / 255.;
        let target = if color.theme_tint.is_some() {
            255. - (255. - l) * scale
        } else {
            l * scale
        };
        let ratio = target.min(255. - target) / l.min(255. - l).max(f64::EPSILON);
        // Word truncates the transformed channels when storing w:val.
        HexColor::Rgb(channels.map(|v| (target + (f64::from(v) - l) * ratio) as u8))
    }
}

macro_rules! settings_part {
    ($package:ty) => {
        impl $package {
            /// Read the settings part related to the main document, for theme languages.
            ///
            /// # Errors
            /// Returns an error if the part or relationship cannot be read.
            pub fn settings_xml(&self) -> crate::Result<Option<std::sync::Arc<Vec<u8>>>> {
                self.related_xml("/settings")
            }
        }
    };
}
settings_part!(crate::Package);
settings_part!(crate::source_backed::Package);
