//! Local DrawingML character overrides.

use litchi_drawingml::text::{Caps, TextPoint};

use super::{GlyphFill, GlyphOutline, Result, Rgb};

/// Additional local run properties. An omitted assignment leaves the source
/// intact. Assigning `None` clears the corresponding local override.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct CharacterFormat<'a> {
    /// East Asian typeface.
    pub east_asian: Option<Option<&'a str>>,
    /// Complex-script typeface.
    pub complex_script: Option<Option<&'a str>>,
    /// Language tag used for proofing the run.
    pub language: Option<Option<&'a str>>,
    /// Letter spacing in hundredths of a point.
    pub spacing: Option<Option<TextPoint>>,
    /// Minimum font size for kerning, in hundredths of a point.
    pub kerning: Option<Option<u32>>,
    /// Baseline offset in thousandths of a percent of the font size.
    pub baseline: Option<Option<i32>>,
    /// Letter case.
    pub caps: Option<Option<Caps>>,
    /// Solid RGB text highlight.
    pub highlight: Option<Option<Rgb>>,
    /// Opacity byte of the assigned text color.
    pub color_alpha: Option<u8>,
    /// Opacity byte of the assigned highlight.
    pub highlight_alpha: Option<u8>,
    /// Fill of the glyphs other than one color. Do not combine it with a
    /// color assignment.
    pub fill: Option<GlyphFill<'a>>,
    /// Outline of the glyphs. Assigning `None` removes it.
    pub outline: Option<Option<GlyphOutline>>,
}

impl CharacterFormat<'_> {
    /// Check the XML characters, length limits and kerning range.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid typeface, language or kerning size.
    pub fn validate(&self) -> Result<()> {
        if self.kerning.flatten().is_some_and(|value| value > 400_000) {
            return Err(super::invalid_property_value(
                "kerning must be between 0 and 400000 hundredths of a point",
            ));
        }
        if self
            .outline
            .flatten()
            .and_then(|outline| outline.width?)
            .is_some_and(|width| width > 20_116_800)
        {
            return Err(super::invalid_property_value(
                "a text outline is at most 1584 points wide",
            ));
        }
        for text in [self.east_asian, self.complex_script, self.language]
            .into_iter()
            .flatten()
            .flatten()
        {
            if text.is_empty() || text.len() > super::MAX_TYPEFACE_BYTES {
                return Err(super::invalid_property_value(
                    "a typeface or language tag must have 1 to 1024 bytes",
                ));
            }
            super::check_characters(text).map_err(|_| {
                super::invalid_property_value("invalid XML character in a font or language tag")
            })?;
        }
        Ok(())
    }
}
