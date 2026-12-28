//! Word theme slots and HSL luminance transforms.
use crate::color::Theme as Key;
use crate::compose::read::theme::ThemeFonts;
use crate::properties::{Color, HexColor};
use crate::settings::ColorSchemeSlot;
use litchi_drawingml::theme::{Palette, Slot, codec};

pub(super) struct Theme {
    pub(super) fonts: ThemeFonts,
    palette: Option<Palette>,
    logical: [Slot; 4],
}

fn physical(key: Key) -> Option<Slot> {
    Some(match key {
        Key::Dark1 => Slot::Dark1,
        Key::Dark2 => Slot::Dark2,
        Key::Light1 => Slot::Light1,
        Key::Light2 => Slot::Light2,
        Key::Hyperlink => Slot::Hyperlink,
        Key::FollowedHyperlink => Slot::FollowedHyperlink,
        other => Slot::from_token(other.as_str())?,
    })
}

impl Theme {
    pub(super) fn new(xml: Option<&[u8]>, preferences: Option<&crate::part_scan::Tree>) -> Self {
        let (fonts, palette) = xml
            .and_then(|x| codec::read_with_format_scheme(x, codec::Limits::DEFAULT).ok())
            .map(|(theme, _)| {
                let languages = [b"eastAsia".as_slice(), b"bidi"].map(|key| {
                    let tree = preferences?;
                    let lang = tree.child(0, b"themeFontLang")?;
                    Some(crate::document::settings_xml::attribute(tree, lang, key)?.1)
                });
                (
                    ThemeFonts::from_set(&theme.fonts, languages),
                    Some(theme.colors),
                )
            })
            .unwrap_or_default();
        let mut logical = [Slot::Light1, Slot::Dark1, Slot::Light2, Slot::Dark2];
        if let Some(tree) = preferences
            && let Some(i) = tree.child(0, b"clrSchemeMapping")
        {
            for (slot, key) in logical.iter_mut().zip(ColorSchemeSlot::ALL) {
                if let Some((_, name)) = crate::document::settings_xml::attribute(
                    tree,
                    i,
                    key.attribute_name().as_bytes(),
                ) && let Some(value) = Key::parse(name).and_then(physical)
                {
                    *slot = value;
                }
            }
        }
        Self {
            fonts,
            palette,
            logical,
        }
    }

    pub(super) fn color(&self, color: Color) -> HexColor {
        let slot = match color.theme {
            Some(Key::Background1) => self.logical[0],
            Some(Key::Text1) => self.logical[1],
            Some(Key::Background2) => self.logical[2],
            Some(Key::Text2) => self.logical[3],
            Some(key) => match physical(key) {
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
