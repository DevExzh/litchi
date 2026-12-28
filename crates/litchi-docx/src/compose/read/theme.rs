//! The fonts a document names through its theme.
//!
//! `w:rFonts` may name a theme slot (`w:asciiTheme="minorHAnsi"`) instead of
//! a font. The slot's font is in the theme part; the East Asian and
//! complex-script slots usually leave it to the script of the language in
//! `w:themeFontLang`.

use super::dom;

/// The Latin, East Asian and complex-script fonts of the major and minor
/// theme fonts.
#[derive(Default)]
pub(crate) struct ThemeFonts([[Option<String>; 3]; 2]);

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

/// The element `name` of a part. The rest of the part, which is most of it, is
/// not parsed.
fn element<'x>(part: &'x [u8], name: &str) -> Option<dom::Tree<'x>> {
    let found = |window: &[u8]| window == name.as_bytes();
    let first = part.windows(name.len()).position(found)?;
    let last = part.windows(name.len()).rposition(found)?;
    let start = part[..first].iter().rposition(|byte| *byte == b'<')?;
    let end = last + part[last..].iter().position(|byte| *byte == b'>')?;
    dom::parse(&part[start..=end])
}

impl ThemeFonts {
    /// Reads the font scheme of the theme part `theme`, for the languages in
    /// the `w:themeFontLang` of the part `settings`.
    pub(crate) fn read(theme: &[u8], settings: Option<&[u8]>) -> Self {
        let Some(theme) = element(theme, "fontScheme") else {
            return Self::default();
        };
        let settings = settings.and_then(|part| element(part, "themeFontLang"));
        let language = |name| settings.as_ref().and_then(|tree| tree.root().attr(name));
        let scripts = [
            None,
            language("eastAsia").and_then(east_asian_script),
            language("bidi").and_then(complex_script),
        ];
        Self(["majorFont", "minorFont"].map(|name| {
            let Some(fonts) = theme.root().child(name) else {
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

    /// Resolve the same slots from an already decoded DrawingML theme.
    pub(crate) fn from_set(
        set: &litchi_drawingml::theme::FontSet,
        languages: [Option<&str>; 2],
    ) -> Self {
        let scripts = [
            None,
            languages[0].and_then(east_asian_script),
            languages[1].and_then(complex_script),
        ];
        Self([set.major(), set.minor()].map(|face| {
            let names = [&face.latin, &face.east_asian, &face.complex_script];
            std::array::from_fn(|i| {
                let value = if names[i].is_empty() {
                    let script = scripts[i]?;
                    &face
                        .scripts
                        .iter()
                        .find(|font| font.code.as_str() == script)?
                        .typeface
                } else {
                    names[i]
                };
                (!value.is_empty()).then(|| value.clone())
            })
        }))
    }

    /// Whether the document has no theme fonts, so that no slot resolves.
    pub(crate) fn is_empty(&self) -> bool {
        self.0.iter().flatten().all(Option::is_none)
    }

    /// The font of an `ST_Theme` slot such as `minorHAnsi`.
    pub(crate) fn font(&self, slot: &str) -> Option<&str> {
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

    #[test]
    fn slots_resolve_by_theme_and_language() {
        let theme = br#"<a:theme><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="Yu Gothic Light"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" typeface="Yu Mincho"/><a:font script="Arab" typeface="Arial"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;
        let settings = br#"<w:settings><w:themeFontLang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/></w:settings>"#;
        let fonts = ThemeFonts::read(theme, Some(settings));
        assert_eq!(fonts.font("majorHAnsi"), Some("Calibri Light"));
        assert_eq!(fonts.font("majorEastAsia"), Some("Yu Gothic Light"));
        assert_eq!(fonts.font("majorBidi"), None);
        assert_eq!(fonts.font("minorAscii"), Some("Calibri"));
        assert_eq!(fonts.font("minorEastAsia"), Some("Yu Mincho"));
        assert_eq!(fonts.font("minorBidi"), Some("Arial"));
        let plain = ThemeFonts::read(theme, None);
        assert_eq!(plain.font("minorEastAsia"), None);
        assert_eq!(plain.font("other"), None);
        for broken in [&b"<a:theme/>"[..], b"fontScheme", b"<a:fontScheme", b"\xff"] {
            assert!(ThemeFonts::read(broken, Some(broken)).is_empty());
        }
    }
}
