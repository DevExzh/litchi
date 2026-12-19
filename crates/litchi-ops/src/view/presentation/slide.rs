//! The slides of a presentation: [`Slide`], and the text the PPTX and PPT
//! readers extract for one, [`PptxSlide`] and [`PptSlide`].
//! [`PresentationView`](crate::PresentationView) returns them.

use crate::Result;

/// The text and name extracted from a PPTX slide.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct PptxSlide {
    /// The slide's text, in reading order.
    pub text: String,
    /// The slide's name (`p:cSld@name`).
    pub name: Option<String>,
    #[cfg(all(feature = "pptx", feature = "markdown"))]
    pub(crate) line_breaks: Vec<std::ops::Range<usize>>,
}

/// The text, one-based number and shape count extracted from a legacy PPT
/// slide.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct PptSlide {
    /// The slide's text.
    pub text: String,
    /// The slide's one-based number in the presentation.
    pub slide_number: usize,
    /// The number of shapes on the slide.
    pub shape_count: usize,
    #[cfg(all(feature = "ppt", feature = "markdown"))]
    pub(crate) line_breaks: Vec<std::ops::Range<usize>>,
}

/// A slide of a presentation.
#[derive(Debug, Clone)]
#[allow(
    clippy::large_enum_variant,
    reason = "variants hold the leaf element by value, so projecting an element allocates nothing beyond it"
)]
#[non_exhaustive]
pub enum Slide {
    /// A legacy PowerPoint (`.ppt`) slide.
    #[cfg(feature = "ppt")]
    Ppt(PptSlide),
    /// A PresentationML (`.pptx`) slide.
    #[cfg(feature = "pptx")]
    Pptx(PptxSlide),
    /// An OpenDocument Presentation slide.
    #[cfg(feature = "odp")]
    Odp(litchi_odp::Slide),
    /// An Apple Keynote slide.
    #[cfg(feature = "keynote")]
    Keynote(litchi_keynote::Slide),
}

impl Slide {
    pub(super) fn into_text(self) -> String {
        match self {
            #[cfg(feature = "ppt")]
            Self::Ppt(data) => data.text,
            #[cfg(feature = "pptx")]
            Self::Pptx(data) => data.text,
            #[cfg(feature = "odp")]
            Self::Odp(slide) => slide.all_text(),
            #[cfg(feature = "keynote")]
            Self::Keynote(slide) => keynote_text(&slide),
        }
    }

    /// The text content of the slide. A Keynote slide's text is its title,
    /// its text blocks and its non-empty text storages, one per line; its
    /// speaker notes are [`Self::notes`]. For Keynote table cells, use
    /// [`PresentationView::slide_texts`](crate::PresentationView::slide_texts).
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

    /// Whether the slide is skipped during a slide show, for Keynote slides
    /// (`Some(true)` for a skipped slide); `None` for the formats whose view
    /// projection does not carry the flag (read it through the node view,
    /// where a slide reports `hidden`).
    #[must_use]
    pub fn hidden(&self) -> Option<bool> {
        match self {
            #[cfg(feature = "keynote")]
            Self::Keynote(slide) => Some(slide.is_skipped()),
            #[allow(
                unreachable_patterns,
                reason = "only Keynote slides carry the flag, and a Keynote-only build has no other"
            )]
            _ => None,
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
