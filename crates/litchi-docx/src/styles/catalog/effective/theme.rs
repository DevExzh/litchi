//! Word theme slots and HSL luminance transforms.
use crate::color::Theme as Key;
use crate::compose::read::theme::ThemeFonts;
use crate::properties::{Color, HexColor};
use crate::settings::ColorSchemeSlot;
use litchi_drawingml::theme::{Palette, Slot, codec};

pub(super) struct Theme {
    pub(super) fonts: ThemeFonts,
    palette: Option<Palette>,
    logical: [Option<Slot>; Key::ALL.len()],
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
        // Resolve each reference once. A mapping target names a physical
        // color, so swapped accents must not be mapped a second time.
        let mapping =
            preferences.and_then(|tree| Some((tree, tree.child(0, b"clrSchemeMapping")?)));
        let mut logical = [None; Key::ALL.len()];
        for key in Key::ALL {
            let (name, default) = match key {
                Key::Background1 => (
                    ColorSchemeSlot::Background1.attribute_name(),
                    Some(Slot::Light1),
                ),
                Key::Text1 => (ColorSchemeSlot::Text1.attribute_name(), Some(Slot::Dark1)),
                Key::Background2 => (
                    ColorSchemeSlot::Background2.attribute_name(),
                    Some(Slot::Light2),
                ),
                Key::Text2 => (ColorSchemeSlot::Text2.attribute_name(), Some(Slot::Dark2)),
                Key::Dark1 | Key::Dark2 | Key::Light1 | Key::Light2 | Key::None => {
                    logical[key as usize] = physical(key);
                    continue;
                },
                other => (other.as_str(), physical(other)),
            };
            logical[key as usize] = mapping
                .and_then(|(tree, i)| {
                    crate::document::settings_xml::attribute(tree, i, name.as_bytes())
                })
                .and_then(|(_, value)| Key::parse(value))
                .and_then(physical)
                .or(default);
        }
        Self {
            fonts,
            palette,
            logical,
        }
    }

    pub(super) fn color(&self, color: Color) -> HexColor {
        self.resolve(color).unwrap_or(color.value)
    }

    fn resolve(&self, color: Color) -> Option<HexColor> {
        let slot = self.logical[color.theme? as usize]?;
        let rgb = self.palette.as_ref()?.color(slot)?.effective_rgb()?;
        Some(Self::transform([rgb.red(), rgb.green(), rgb.blue()], color))
    }
    fn transform(channels: [u8; 3], color: Color) -> HexColor {
        let Some(factor) = color.theme_tint.or(color.theme_shade) else {
            return HexColor::Rgb(channels);
        };
        if factor == 255 {
            return HexColor::Rgb(channels);
        }
        if factor == 0 {
            return HexColor::Rgb([if color.theme_tint.is_some() { 255 } else { 0 }; 3]);
        }
        // Keep twice the luminance so odd channel sums retain the half step.
        // Quantize the position of the middle channel within the hue sector
        // before scaling the chroma, as in Word's saved color values.
        let [r, g, b] = channels.map(u32::from);
        let low = r.min(g).min(b);
        let high = r.max(g).max(b);
        let sum = high + low;
        let distance = high - low;
        let factor = u32::from(factor);
        let target = if color.theme_tint.is_some() {
            510 * 255 - (510 - sum) * factor
        } else {
            sum * factor
        };
        let saturation = 510 * distance / sum.min(510 - sum).max(1);
        let chroma = target.min(510 * 255 - target) * saturation;
        let result = channels.map(|v| {
            let pos = 255 * (u32::from(v) - low) / distance.max(1);
            let offset = i64::from(chroma) * (2 * i64::from(pos) - 255);
            let value = i64::from(target) * 510 * 255 + offset;
            (value / (510 * 510 * 255)) as u8
        });
        // Retain the producer's last channel bits only within the HSL
        // quantization interval. A changed theme can leave stale RGB behind.
        if distance != 0
            && let HexColor::Rgb(saved) = color.value
            && saved
                .into_iter()
                .zip(result)
                .all(|(a, b)| a.abs_diff(b) <= 1)
        {
            return color.value;
        }
        HexColor::Rgb(result)
    }
}

impl super::Resolver {
    /// Conversion needs to distinguish a missing theme from automatic colour.
    pub(crate) fn theme_color(&self, color: Color) -> Option<HexColor> {
        self.theme.resolve(color)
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
