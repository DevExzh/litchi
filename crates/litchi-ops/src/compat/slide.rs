//! Presentation slide wrappers: [`Slide`], [`SlideData`] and
//! [`LegacySlideData`].
//!
//! Moved from the facade's `presentation::{slide, types}`. The
//! [`PresentationView`](crate::PresentationView) family view returns them.
//!
//! **Scheduled for deletion**, with the rest of [`crate::compat`].

use crate::Result;

/// The text and name extracted from a PPTX slide.
///
/// **Scheduled for deletion**, with the rest of [`crate::compat`].
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct SlideData {
    /// The slide's text, in reading order.
    pub text: String,
    /// The slide's name (`p:cSld@name`).
    pub name: Option<String>,
}

/// The text, one-based number and shape count extracted from a legacy PPT
/// slide.
///
/// **Scheduled for deletion**, with the rest of [`crate::compat`].
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct LegacySlideData {
    /// The slide's text.
    pub text: String,
    /// The slide's one-based number in the presentation.
    pub slide_number: usize,
    /// The number of shapes on the slide.
    pub shape_count: usize,
}

/// A slide of a presentation.
///
/// **Scheduled for deletion**, with the rest of [`crate::compat`].
#[derive(Debug, Clone)]
#[allow(
    clippy::large_enum_variant,
    reason = "moved unchanged from the facade, where boxing the large variant would have broken the public API"
)]
#[non_exhaustive]
pub enum Slide {
    /// A legacy PowerPoint (`.ppt`) slide.
    #[cfg(feature = "ppt")]
    Ppt(LegacySlideData),
    /// A PresentationML (`.pptx`) slide.
    #[cfg(feature = "pptx")]
    Pptx(SlideData),
    /// An OpenDocument Presentation slide.
    #[cfg(feature = "odp")]
    Odp(litchi_odp::Slide),
    /// An Apple Keynote slide.
    #[cfg(feature = "keynote")]
    Keynote(litchi_keynote::Slide),
}

impl Slide {
    /// The text content of the slide. A Keynote slide's text is its title,
    /// its text blocks and its non-empty text storages, one per line; its
    /// speaker notes are [`Self::notes`].
    ///
    /// Scheduled for deletion.
    ///
    /// # Errors
    ///
    /// None today; the `Result` keeps the surface uniform.
    pub fn text(&self) -> Result<String> {
        match self {
            #[cfg(feature = "ppt")]
            Self::Ppt(data) => Ok(data.text.clone()),
            #[cfg(feature = "pptx")]
            Self::Pptx(data) => Ok(data.text.clone()),
            #[cfg(feature = "odp")]
            Self::Odp(slide) => Ok(slide.all_text()),
            #[cfg(feature = "keynote")]
            Self::Keynote(slide) => Ok(keynote_text(slide)),
        }
    }

    /// The slide's one-based position in the presentation, for legacy
    /// PowerPoint slides; `None` for PPTX and ODP slides.
    ///
    /// Scheduled for deletion.
    #[must_use]
    pub fn number(&self) -> Option<usize> {
        match self {
            #[cfg(feature = "ppt")]
            Self::Ppt(data) => Some(data.slide_number),
            #[cfg(feature = "pptx")]
            Self::Pptx(_) => None,
            #[cfg(feature = "odp")]
            Self::Odp(_) => None,
            #[cfg(feature = "keynote")]
            Self::Keynote(_) => None,
        }
    }

    /// The title visible on the slide canvas, for ODP and Keynote slides with
    /// a semantic title; `None` for legacy PowerPoint and PPTX slides, whose
    /// extracted data does not model a distinct title.
    ///
    /// Scheduled for deletion.
    ///
    /// # Errors
    ///
    /// Returns the ODP typed error when the slide's title cannot be read.
    pub fn title(&self) -> Result<Option<String>> {
        match self {
            #[cfg(feature = "ppt")]
            Self::Ppt(_) => Ok(None),
            #[cfg(feature = "pptx")]
            Self::Pptx(_) => Ok(None),
            #[cfg(feature = "odp")]
            Self::Odp(slide) => Ok(slide
                .title()
                .map_err(|error| {
                    crate::Error::from(error).with_format(litchi_core::FileFormat::Odp)
                })?
                .map(str::to_owned)),
            #[cfg(feature = "keynote")]
            Self::Keynote(slide) => Ok(slide.title().map(str::to_owned)),
        }
    }

    /// The number of shapes on the slide, for legacy PowerPoint slides;
    /// `None` for PPTX and ODP slides.
    ///
    /// Scheduled for deletion.
    #[must_use]
    pub fn shape_count(&self) -> Option<usize> {
        match self {
            #[cfg(feature = "ppt")]
            Self::Ppt(data) => Some(data.shape_count),
            #[cfg(feature = "pptx")]
            Self::Pptx(_) => None,
            #[cfg(feature = "odp")]
            Self::Odp(_) => None,
            #[cfg(feature = "keynote")]
            Self::Keynote(_) => None,
        }
    }

    /// The slide's non-content name, for PPTX slides and Keynote navigator
    /// names; `None` when the format does not expose a name or the slide has
    /// none.
    ///
    /// Scheduled for deletion.
    ///
    /// # Errors
    ///
    /// None today; the `Result` keeps the surface uniform.
    pub fn name(&self) -> Result<Option<String>> {
        match self {
            #[cfg(feature = "ppt")]
            Self::Ppt(_) => Ok(None),
            #[cfg(feature = "pptx")]
            Self::Pptx(data) => Ok(data.name.clone()),
            #[cfg(feature = "odp")]
            Self::Odp(_) => Ok(None),
            #[cfg(feature = "keynote")]
            Self::Keynote(slide) => Ok(slide.name().map(str::to_owned)),
        }
    }

    /// The slide's speaker notes, for Keynote slides that have them; `None`
    /// for the other formats, whose view slides do not carry notes (read
    /// them through the node view, at `/slide[N]/notes`).
    #[must_use]
    pub fn notes(&self) -> Option<&str> {
        match self {
            #[cfg(feature = "keynote")]
            Self::Keynote(slide) => slide.notes(),
            #[allow(
                unreachable_patterns,
                reason = "only Keynote slides carry notes, and a Keynote-only build has no other"
            )]
            _ => None,
        }
    }
}

/// The text of a Keynote slide without its speaker notes.
#[cfg(feature = "keynote")]
fn keynote_text(slide: &litchi_keynote::Slide) -> String {
    let mut lines: Vec<&str> = Vec::new();
    lines.extend(slide.title());
    lines.extend(slide.text_content().iter().map(String::as_str));
    lines.extend(
        slide
            .text_storages()
            .iter()
            .filter(|storage| !storage.is_empty())
            .map(|storage| storage.text()),
    );
    lines.join("\n")
}
