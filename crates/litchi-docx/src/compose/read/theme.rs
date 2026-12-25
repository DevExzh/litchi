//! The fonts a document names through its theme.
//!
//! `w:rFonts` may name a theme slot (`w:asciiTheme="minorHAnsi"`) instead of
//! a font. The slot's font is in the theme part; the East Asian and
//! complex-script slots usually leave it to the script of the language in
//! `w:themeFontLang`.

use super::dom::Node;

/// The Latin, East Asian and complex-script fonts of the major and minor
/// theme fonts.
#[derive(Default)]
pub(super) struct ThemeFonts([[Option<String>; 3]; 2]);

fn east_asian_script(language: &str) -> Option<&'static str> {
    let language = language.to_ascii_lowercase();
    match language.split('-').next()? {
        "ja" => Some("Jpan"),
        "ko" => Some("Hang"),
        "zh" if ["tw", "hk", "mo", "hant"]
            .iter()
            .any(|region| language.ends_with(region)) =>
        {
            Some("Hant")
        },
        "zh" => Some("Hans"),
        _ => None,
    }
}

fn complex_script(language: &str) -> Option<&'static str> {
    match language.to_ascii_lowercase().split('-').next()? {
        "ar" | "fa" | "ur" => Some("Arab"),
        "he" => Some("Hebr"),
        "hi" | "mr" | "ne" => Some("Deva"),
        "th" => Some("Thai"),
        "vi" => Some("Viet"),
        _ => None,
    }
}

impl ThemeFonts {
    /// Reads the font scheme of a theme part. `language` is the settings'
    /// `w:themeFontLang`.
    pub(super) fn read(theme: Node<'_>, language: Option<Node<'_>>) -> Self {
        let language = |name| language.and_then(|node| node.attr(name));
        let scripts = [
            None,
            language("eastAsia").and_then(east_asian_script),
            language("bidi").and_then(complex_script),
        ];
        Self(["majorFont", "minorFont"].map(|name| {
            let Some(fonts) = theme.find(name) else {
                return [None, None, None];
            };
            let mut slot = 0;
            ["latin", "ea", "cs"].map(|element| {
                let script = scripts[slot];
                slot += 1;
                fonts
                    .child(element)
                    .and_then(|font| font.attr("typeface"))
                    .filter(|font| !font.is_empty())
                    .or_else(|| {
                        fonts
                            .children_named("font")
                            .find(|font| script.is_some() && font.attr("script") == script)?
                            .attr("typeface")
                    })
                    .map(str::to_owned)
            })
        }))
    }

    /// Whether the document has no theme fonts, so that no slot resolves.
    pub(super) fn is_empty(&self) -> bool {
        self.0.iter().flatten().all(Option::is_none)
    }

    /// The font of an `ST_Theme` slot such as `minorHAnsi`.
    pub(super) fn font(&self, slot: &str) -> Option<&str> {
        let (fonts, script) = match slot.strip_prefix("major") {
            Some(script) => (&self.0[0], script),
            None => (&self.0[1], slot.strip_prefix("minor")?),
        };
        match script {
            "Ascii" | "HAnsi" => fonts[0].as_deref(),
            "EastAsia" => fonts[1].as_deref(),
            "Bidi" => fonts[2].as_deref(),
            _ => None,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::compose::read::dom;

    #[test]
    fn slots_resolve_by_theme_and_language() {
        let theme = dom::parse(
            br#"<a:theme><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="Yu Gothic Light"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" typeface="Yu Mincho"/><a:font script="Arab" typeface="Arial"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#,
        )
        .unwrap();
        let settings = dom::parse(
            br#"<w:settings><w:themeFontLang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/></w:settings>"#,
        )
        .unwrap();
        let fonts = ThemeFonts::read(theme.root(), settings.root().child("themeFontLang"));
        assert_eq!(fonts.font("majorHAnsi"), Some("Calibri Light"));
        assert_eq!(fonts.font("majorEastAsia"), Some("Yu Gothic Light"));
        assert_eq!(fonts.font("majorBidi"), None);
        assert_eq!(fonts.font("minorAscii"), Some("Calibri"));
        assert_eq!(fonts.font("minorEastAsia"), Some("Yu Mincho"));
        assert_eq!(fonts.font("minorBidi"), Some("Arial"));
        let plain = ThemeFonts::read(theme.root(), None);
        assert_eq!(plain.font("minorEastAsia"), None);
        assert_eq!(plain.font("other"), None);
    }
}
