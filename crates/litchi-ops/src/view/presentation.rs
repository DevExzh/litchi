//! The presentation family view, [`PresentationView`], and the slides it
//! returns.

mod slide;

pub use slide::{PptSlide, PptxSlide, Slide};

use litchi_core::FileFormat;
use litchi_core::{
    SequentialTextWriter, TextObjectKind, TextOutputError, TextOutputOptions, TextOutputReport,
};
use std::io::Write;

#[cfg(feature = "odp")]
use crate::format::odp::Odp;
#[cfg(feature = "ppt")]
use crate::format::ppt::Ppt;
#[cfg(feature = "pptx")]
use crate::format::pptx::Pptx;
use crate::{Code, Error, Result};

/// The presentation view of a [`File`](crate::File): the slides of PPT, PPTX,
/// ODP and Keynote presentations.
///
/// [`File::presentation`](crate::File::presentation) returns it. A
/// source-backed PPTX reads only the slides it is asked for and reports a
/// source changed after open as [`Code::IoError`].
/// PPTX slide catalogs and slide sizes are format-specific; read them on the
/// `Pptx` handle.
///
/// ```no_run
/// # fn main() -> litchi_ops::Result<()> {
/// let file = litchi_ops::open("deck.pptx")?;
/// for slide in file.presentation()?.slides()? {
///     println!("{}", slide.text()?);
/// }
/// # Ok(())
/// # }
/// ```
#[derive(Clone, Copy)]
pub struct PresentationView<'a>(Inner<'a>);

/// A lazy, fallible sequence of presentation slides.
pub struct SlideIter<'a> {
    view: PresentationView<'a>,
    next: usize,
    end: usize,
}

impl Iterator for SlideIter<'_> {
    type Item = Result<Slide>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.next >= self.end {
            return None;
        }
        let index = self.next;
        self.next += 1;
        Some(self.view.slide(index).and_then(|slide| {
            slide
                .ok_or_else(|| Error::new(Code::PathNotFound, "slide index is no longer available"))
        }))
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        let remaining = self.end.saturating_sub(self.next);
        (remaining, Some(remaining))
    }
}

impl ExactSizeIterator for SlideIter<'_> {}

/// The handle a [`PresentationView`] reads, for the crate's adapters built
/// on the view.
#[derive(Clone, Copy)]
pub(crate) enum Inner<'a> {
    #[cfg(feature = "pptx")]
    Pptx(&'a Pptx),
    #[cfg(feature = "ppt")]
    Ppt(&'a Ppt),
    #[cfg(feature = "odp")]
    Odp(&'a Odp),
    #[cfg(feature = "keynote")]
    Keynote {
        /// The unified handle, which Markdown output converts through.
        #[cfg_attr(
            not(feature = "markdown"),
            expect(dead_code, reason = "the Markdown adapter is the only reader")
        )]
        handle: &'a crate::format::iwork::Iwork,
        package: &'a litchi_keynote::Package,
    },
}

/// The slides of a Keynote package.
#[cfg(feature = "keynote")]
fn keynote_slides(package: &litchi_keynote::Package) -> Result<&[litchi_keynote::Slide]> {
    package.slides().map_err(|error| {
        crate::format::iwork::leaf_error(
            crate::format::iwork::LeafError::Keynote(error),
            FileFormat::Keynote,
        )
    })
}

#[cfg(feature = "pptx")]
fn pptx_slide(slide: crate::format::pptx::Slide) -> Slide {
    let parts = slide.into_parts();
    Slide::Pptx(PptxSlide {
        text: parts.text,
        name: Some(parts.name),
        #[cfg(feature = "markdown")]
        line_breaks: parts.line_breaks,
    })
}

#[cfg(feature = "keynote")]
fn keynote_slide_text(
    package: &litchi_keynote::Package,
    slide: &litchi_keynote::Slide,
) -> Result<String> {
    crate::format::iwork::plain::slide_text(package, slide)
        .map_err(|error| error.with_format(FileFormat::Keynote))
}

#[cfg(feature = "ppt")]
fn ppt_slide(slide: &litchi_ppt::Slide<'_>) -> Result<Slide> {
    Ok(Slide::Ppt(PptSlide {
        text: slide.text()?.to_string(),
        slide_number: slide.slide_number(),
        shape_count: slide.shape_count().unwrap_or(0),
        #[cfg(feature = "markdown")]
        line_breaks: Vec::new(),
    }))
}

/// A `PowerPoint` 95 slide: its text, number and shape count.
#[cfg(feature = "ppt")]
fn powerpoint95_slide(slide: &litchi_ppt::powerpoint95::Slide) -> Slide {
    Slide::Ppt(PptSlide {
        text: slide.text(),
        slide_number: slide.number(),
        shape_count: slide.shape_count(),
        #[cfg(feature = "markdown")]
        line_breaks: {
            let mut start = 0;
            let mut ranges = Vec::new();
            for text in slide
                .texts()
                .iter()
                .map(|shape| shape.text())
                .filter(|text| !text.trim().is_empty())
            {
                ranges.extend(
                    text.match_indices('\x0b')
                        .map(|(i, _)| start + i..start + i + 1),
                );
                start += text.len() + 1;
            }
            ranges
        },
    })
}

impl<'a> PresentationView<'a> {
    #[cfg(feature = "pptx")]
    pub(crate) fn pptx(handle: &'a Pptx) -> Self {
        Self(Inner::Pptx(handle))
    }

    #[cfg(feature = "ppt")]
    pub(crate) fn ppt(handle: &'a Ppt) -> Self {
        Self(Inner::Ppt(handle))
    }

    #[cfg(feature = "odp")]
    pub(crate) fn odp(handle: &'a Odp) -> Self {
        Self(Inner::Odp(handle))
    }

    #[cfg(feature = "keynote")]
    pub(crate) fn keynote(
        handle: &'a crate::format::iwork::Iwork,
        package: &'a litchi_keynote::Package,
    ) -> Self {
        Self(Inner::Keynote { handle, package })
    }

    /// The handle this view reads.
    #[cfg_attr(
        not(feature = "markdown"),
        expect(dead_code, reason = "the Markdown adapter is the only reader")
    )]
    pub(crate) fn inner(&self) -> Inner<'a> {
        self.0
    }

    /// The format of the presentation.
    #[must_use]
    pub fn format(&self) -> FileFormat {
        match self.0 {
            #[cfg(feature = "pptx")]
            Inner::Pptx(_) => FileFormat::Pptx,
            #[cfg(feature = "ppt")]
            Inner::Ppt(_) => FileFormat::Ppt,
            #[cfg(feature = "odp")]
            Inner::Odp(_) => FileFormat::Odp,
            #[cfg(feature = "keynote")]
            Inner::Keynote { .. } => FileFormat::Keynote,
        }
    }

    /// The number of slides.
    ///
    /// # Errors
    ///
    /// Returns [`Code::IoError`] when a source-backed
    /// presentation changed after open, and the format's typed error when its
    /// slide list cannot be read.
    pub fn slide_count(&self) -> Result<usize> {
        match self.0 {
            #[cfg(feature = "pptx")]
            Inner::Pptx(pptx) => pptx.slide_count(),
            #[cfg(feature = "ppt")]
            Inner::Ppt(ppt) => ppt.slide_count(),
            #[cfg(feature = "odp")]
            Inner::Odp(odp) => odp.slide_count(),
            #[cfg(feature = "keynote")]
            Inner::Keynote { package, .. } => Ok(keynote_slides(package)?.len()),
        }
    }

    /// Every slide, in presentation order.
    ///
    /// # Errors
    ///
    /// As [`Self::slide_count`], and the format's typed error when a slide
    /// cannot be read.
    pub fn slides(&self) -> Result<Vec<Slide>> {
        match self.0 {
            #[cfg(feature = "pptx")]
            Inner::Pptx(pptx) => Ok(pptx.slides()?.into_iter().map(pptx_slide).collect()),
            #[cfg(feature = "ppt")]
            Inner::Ppt(ppt) => match ppt.powerpoint95() {
                Some(presentation) => {
                    ppt.check_source()?;
                    Ok(presentation
                        .slides()
                        .iter()
                        .map(powerpoint95_slide)
                        .collect())
                },
                None => ppt.reader()?.slides()?.iter().map(ppt_slide).collect(),
            },
            #[cfg(feature = "odp")]
            Inner::Odp(odp) => Ok(odp.slides()?.into_iter().map(Slide::Odp).collect()),
            #[cfg(feature = "keynote")]
            Inner::Keynote { package, .. } => Ok(keynote_slides(package)?
                .iter()
                .cloned()
                .map(Slide::Keynote)
                .collect()),
        }
    }

    /// Plain text for each slide in presentation order, including empty slides.
    /// Keynote text includes body tables at their positions and speaker notes
    /// after the body. Resolving table cells requires the open presentation.
    ///
    /// # Errors
    ///
    /// As [`Self::slides`], and the format's typed error when the contents
    /// of a Keynote table cannot be read.
    pub fn slide_texts(&self) -> Result<Vec<String>> {
        #[cfg(feature = "keynote")]
        #[allow(
            irrefutable_let_patterns,
            reason = "the Keynote-only feature set has one presentation variant"
        )]
        if let Inner::Keynote { package, .. } = self.0 {
            return keynote_slides(package)?
                .iter()
                .map(|slide| keynote_slide_text(package, slide))
                .collect();
        }
        Ok(self.slides()?.into_iter().map(Slide::into_text).collect())
    }

    /// The slide at zero-based `position`, or `None` past the last slide.
    /// A source-backed PPTX reads only the selected slide.
    ///
    /// # Errors
    ///
    /// As [`Self::slides`], for the selected slide.
    pub fn slide(&self, position: impl Into<litchi_core::Position>) -> Result<Option<Slide>> {
        let position = position.into().get();
        match self.0 {
            #[cfg(feature = "pptx")]
            Inner::Pptx(pptx) => Ok(pptx.slide(position)?.map(pptx_slide)),
            #[cfg(feature = "ppt")]
            Inner::Ppt(ppt) => match ppt.powerpoint95() {
                Some(presentation) => {
                    ppt.check_source()?;
                    Ok(presentation.slides().get(position).map(powerpoint95_slide))
                },
                None => ppt
                    .reader()?
                    .slide_at(position)?
                    .map(|slide| ppt_slide(&slide))
                    .transpose(),
            },
            #[cfg(feature = "odp")]
            Inner::Odp(odp) => Ok(odp.slide(position)?.map(Slide::Odp)),
            #[cfg(feature = "keynote")]
            Inner::Keynote { package, .. } => Ok(keynote_slides(package)?
                .get(position)
                .cloned()
                .map(Slide::Keynote)),
        }
    }

    /// Lazily read every slide in presentation order.
    ///
    /// Each slide is decoded only when the iterator advances. A source-backed
    /// presentation therefore permits callers to stop after an early slide
    /// without materializing the remaining slide bodies.
    pub fn slides_iter(&self) -> Result<SlideIter<'a>> {
        let end = self.slide_count()?;
        Ok(SlideIter {
            view: *self,
            next: 0,
            end,
        })
    }

    /// Stream slide text to a caller-owned sink with bounded output.
    pub fn write_text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<Error>> {
        #[cfg(feature = "pptx")]
        #[allow(irrefutable_let_patterns)]
        if let Inner::Pptx(pptx) = self.0 {
            return pptx.write_text_to(output, options);
        }
        #[cfg(feature = "keynote")]
        #[allow(
            irrefutable_let_patterns,
            reason = "the Keynote-only feature set has one presentation variant"
        )]
        if let Inner::Keynote { package, .. } = self.0 {
            let mut writer = SequentialTextWriter::new(output, options);
            for slide in keynote_slides(package).map_err(|error| writer.document_error(error))? {
                let text = keynote_slide_text(package, slide)
                    .map_err(|error| writer.document_error(error))?;
                writer.write_object(TextObjectKind::Slide, &text)?;
            }
            return Ok(writer.finish());
        }
        let mut writer = SequentialTextWriter::new(output, options);
        let slides = self
            .slides_iter()
            .map_err(|error| writer.document_error(error))?;
        for slide in slides {
            let slide = slide.map_err(|error| writer.document_error(error))?;
            let text = slide.text().map_err(|error| writer.document_error(error))?;
            writer.write_object(TextObjectKind::Slide, &text)?;
        }
        Ok(writer.finish())
    }

    /// Slide text for the Markdown adapter: `(slide number, text)` per slide.
    /// Legacy PowerPoint takes its fast path, which skips shape parsing; the
    /// other formats project [`Self::slides`].
    ///
    /// # Errors
    ///
    /// As [`Self::slides`].
    #[cfg(any(
        all(
            feature = "markdown",
            any(feature = "ppt", feature = "pptx", feature = "odp")
        ),
        all(test, any(feature = "ppt", feature = "pptx"))
    ))]
    pub(crate) fn extract_text_for_markdown(
        &self,
        text: impl Fn(&Slide) -> Result<String>,
    ) -> Result<Vec<(usize, String)>> {
        match self.0 {
            #[cfg(feature = "ppt")]
            Inner::Ppt(ppt) if ppt.powerpoint95().is_none() => {
                Ok(ppt.reader()?.extract_text_fast()?)
            },
            // A PowerPoint 95 presentation and the other formats project
            // their slides.
            _ => self
                .slides()?
                .iter()
                .enumerate()
                .map(|(index, slide)| text(slide).map(|text| (index + 1, text)))
                .collect(),
        }
    }
}

impl std::fmt::Debug for PresentationView<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("PresentationView")
            .field("format", &self.format())
            .finish_non_exhaustive()
    }
}
