//! The PPTX side of the slide converters: `litchi-pptx`'s authoring reader
//! and writer, with their issues and limits turned into findings.

use litchi_core::FileFormat;

use super::model::{
    self as authoring, Container, Deck, Effect, Issue, PictureFormat, Shape, ShapeKind, Subject,
};
use crate::error::{Error, Result};
use crate::report::{Category, ImageKind, Location, Reason, Recorder, ShapeContainer, TargetLimit};

/// The largest slide side a PPTX presentation holds, in EMUs.
const MAX_SLIDE_SIDE: i64 = 51_206_400;
/// The smallest slide side a PPTX presentation holds, in EMUs.
const MIN_SLIDE_SIDE: i64 = 914_400;

/// Reads `package`, recording what the model approximated or left out and
/// counting what it holds.
pub(super) fn read(
    package: &litchi_pptx::Package,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<authoring::SourceDeck> {
    let mut actions = authoring::DrawingActions::default();
    let mut media = authoring::MediaAssets::default();
    let deck = if target == FileFormat::Ppt {
        authoring::read_for_conversion(package, &mut media, &mut actions)
    } else {
        authoring::read(package)
    }
    .map_err(|error| Error::read(FileFormat::Pptx, error))?;
    // Report the named frame before any generic animation finding.
    for (slide, description) in media.playback_losses.drain(..) {
        recorder.unmapped(Category::Media, Location::Slide { slide }, &description)?;
    }
    for (site, description) in actions.losses.drain(..) {
        recorder.unmapped(Category::Hyperlinks, location(site), &description)?;
    }
    record_deck(&deck, recorder)?;
    Ok(authoring::SourceDeck {
        media,
        ..deck.into()
    })
}

pub(super) fn record_deck(deck: &Deck, recorder: &mut Recorder<'_>) -> Result<()> {
    for issue in &deck.issues {
        // A slide media frame remains in the deck even without a payload.
        // Report it once at the same model index as a malformed payload.
        if matches!(issue.subject, Subject::Media)
            && matches!(
                issue.location,
                authoring::Location::Shape {
                    container: Container::Slide(_),
                    ..
                }
            )
        {
            continue;
        }
        record(issue, recorder)?;
    }
    count(deck, recorder);
    Ok(())
}

/// Writes `deck`, preparing its pictures for PPTX and applying its document
/// properties.
pub(super) fn write(
    source: authoring::SourceDeck,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_pptx::Package> {
    let opc = assemble(source, recorder)?;
    litchi_pptx::Package::from_opc_package(opc)
        .map_err(|error| Error::write(FileFormat::Pptx, error))
}

pub(super) fn assemble(
    source: authoring::SourceDeck,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_opc::OpcPackage> {
    let authoring::SourceDeck {
        mut deck,
        media,
        document_summary,
        thumbnail,
    } = source;
    for side in [deck.width, deck.height] {
        if !(MIN_SLIDE_SIDE..=MAX_SLIDE_SIDE).contains(&side) {
            recorder.degraded(
                Category::SlideSize,
                Location::Document,
                Reason::ExceedsTargetLimit {
                    limit: TargetLimit::NumericRange,
                    value: side.unsigned_abs(),
                    maximum: MAX_SLIDE_SIDE.unsigned_abs(),
                },
            )?;
        }
    }
    deck.width = deck.width.clamp(MIN_SLIDE_SIDE, MAX_SLIDE_SIDE);
    deck.height = deck.height.clamp(MIN_SLIDE_SIDE, MAX_SLIDE_SIDE);
    for (index, image) in deck.images.iter_mut().enumerate() {
        let location = Location::Image { index };
        let prepared = crate::shared::image::prepare(
            &image.bytes,
            image_kind(image.kind),
            FileFormat::Pptx,
            location,
            recorder,
        )?;
        match prepared {
            Some(picture) => {
                let kind = picture_format(picture.kind);
                if let std::borrow::Cow::Owned(bytes) = picture.bytes {
                    image.bytes = bytes;
                }
                image.kind = kind;
            },
            None => {
                image.bytes = Vec::new();
                image.kind = PictureFormat::Other;
            },
        }
    }
    for (slide, content) in deck.slides.iter().enumerate() {
        connector_text(&content.shapes, ShapeContainer::Slide(slide), recorder)?;
    }
    let metadata = deck.metadata.take();
    let opc = authoring::assemble_with_media(deck, media)
        .map_err(|error| Error::write(FileFormat::Pptx, error))?;
    let audit = xml_minifier::audit::Limits::builder()
        .attributes(recorder.options().limits.max_xml_attributes)
        .map_err(|e| Error::LimitExceeded {
            limit: crate::LimitKind::XmlAttributes,
            observed: e.requested() as u64,
            maximum: e.ceiling() as u64,
        })?
        .build();
    let opc = opc.with_xml_audit_limits(audit);
    let mut opc = super::metadata::write(opc, metadata, document_summary.as_ref(), recorder)?;
    if let Some(thumbnail) = thumbnail {
        thumbnail.add_to(&mut opc)?;
    }
    Ok(opc)
}

/// A connector has no text body in PresentationML.
fn connector_text(
    shapes: &[Shape],
    container: ShapeContainer,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    for (index, shape) in shapes.iter().enumerate() {
        match &shape.kind {
            ShapeKind::Connector if shape.text.as_ref().is_some_and(|text| !text.is_empty()) => {
                recorder.dropped(
                    Category::Text,
                    Location::Shape { container, index },
                    Reason::NotRepresentable,
                )?;
            },
            ShapeKind::Group { children, .. } => connector_text(children, container, recorder)?,
            _ => {},
        }
    }
    Ok(())
}

fn location(site: authoring::Location) -> Location {
    match site {
        authoring::Location::Slide { slide } => Location::Slide { slide },
        authoring::Location::Master { index } => Location::Master { index },
        authoring::Location::Layout { index } => Location::Layout { index },
        authoring::Location::Shape { container, index } => Location::Shape {
            container: match container {
                Container::Slide(slide) => ShapeContainer::Slide(slide),
                Container::Master(master) => ShapeContainer::Master(master),
                Container::Layout(layout) => ShapeContainer::Layout(layout),
            },
            index,
        },
        _ => Location::Document,
    }
}

fn record(issue: &Issue, recorder: &mut Recorder<'_>) -> Result<()> {
    let category = match issue.subject {
        Subject::Shapes => Category::Shapes,
        Subject::Text => Category::Text,
        Subject::Images => Category::Images,
        Subject::MastersLayouts => Category::MastersLayouts,
        Subject::Media => Category::Media,
        Subject::EmbeddedObjects => Category::EmbeddedObjects,
        Subject::Charts => Category::Charts,
        Subject::Diagrams => Category::Diagrams,
        Subject::Ink => Category::Ink,
        Subject::Tables => Category::Tables,
        Subject::Comments => Category::Comments,
        Subject::Animations => Category::Animations,
        Subject::Transitions => Category::Transitions,
        Subject::Equations => Category::Equations,
        Subject::Fonts => Category::Fonts,
        Subject::Macros => Category::Macros,
        Subject::Handouts => Category::Handouts,
        _ => Category::Other,
    };
    let location = location(issue.location);
    match issue.subject {
        Subject::Transparency => {
            return recorder.unmapped(Category::Shapes, location, "drawing transparency");
        },
        Subject::Outlines => return recorder.unmapped(Category::Shapes, location, "outline style"),
        Subject::Hyperlinks => {
            return recorder.unmapped(
                Category::Hyperlinks,
                location,
                "unresolved hyperlink or hover action",
            );
        },
        Subject::ScreenTips => {
            return recorder.unmapped(Category::Hyperlinks, location, "hyperlink screen tip");
        },
        _ => {},
    }
    match issue.effect {
        Effect::Unreadable => recorder.dropped(category, location, Reason::UnreadableSource),
        Effect::NotRead => recorder.dropped(category, location, Reason::NotYetSupported),
        Effect::NotRepresentable => recorder.dropped(category, location, Reason::NotRepresentable),
        Effect::PreviewOnly => recorder.degraded(category, location, Reason::ReplacedByPicture),
        Effect::Flattened => recorder.degraded(category, location, Reason::FlattenedToText),
        _ => recorder.degraded(category, location, Reason::Approximated),
    }
}

/// Counts what a read deck holds.
fn count(deck: &Deck, recorder: &mut Recorder<'_>) {
    fn shapes(list: &[Shape], recorder: &mut Recorder<'_>) {
        for shape in list {
            match &shape.kind {
                ShapeKind::Opaque {
                    what: super::model::Opaque::OleObject,
                    payload: Some(_),
                    ..
                } => {
                    recorder.converted(Category::EmbeddedObjects, 1);
                },
                ShapeKind::Opaque { .. } => {},
                ShapeKind::Group { children, .. } => {
                    recorder.converted(Category::Shapes, 1);
                    shapes(children, recorder);
                },
                ShapeKind::Table(_) => {
                    recorder.converted(Category::Shapes, 1);
                    recorder.converted(Category::Tables, 1);
                },
                _ => recorder.converted(Category::Shapes, 1),
            }
            if shape.placeholder.is_some() {
                recorder.converted(Category::Placeholders, 1);
            }
            if shape.click.is_some() {
                recorder.converted(Category::Hyperlinks, 1);
            }
            if let Some(text) = &shape.text {
                if !text.is_empty() {
                    recorder.converted(Category::Text, 1);
                }
                let links = text
                    .paragraphs
                    .iter()
                    .flat_map(|paragraph| &paragraph.runs)
                    .filter(|run| run.props.link.is_some())
                    .count();
                recorder.converted(Category::Hyperlinks, links as u64);
            }
        }
    }
    recorder.converted(Category::SlideSize, 1);
    recorder.converted(Category::Themes, 1);
    for master in &deck.masters {
        recorder.converted(Category::MastersLayouts, 1 + master.layouts.len() as u64);
        shapes(&master.shapes, recorder);
        for layout in &master.layouts {
            shapes(&layout.shapes, recorder);
        }
    }
    for slide in &deck.slides {
        shapes(&slide.shapes, recorder);
        if slide.notes.is_some() {
            recorder.converted(Category::SpeakerNotes, 1);
        }
        if slide.transition.is_some() {
            recorder.converted(Category::Transitions, 1);
        }
        if slide
            .timing
            .as_ref()
            .is_some_and(|timing| !timing.is_empty())
        {
            recorder.converted(
                Category::Animations,
                slide
                    .timing
                    .as_ref()
                    .map_or(0, |timing| timing.len() as u64),
            );
        }
        if slide.background.is_some() {
            recorder.converted(Category::Backgrounds, 1);
        }
        recorder.converted(Category::Comments, slide.comments.len() as u64);
    }
    recorder.converted(Category::SlideShows, deck.custom_shows.len() as u64);
    if deck.metadata.is_some() {
        recorder.converted(Category::Metadata, 1);
    }
}

/// The report's name for a picture encoding.
pub(super) const fn image_kind(format: PictureFormat) -> ImageKind {
    match format {
        PictureFormat::Png => ImageKind::Png,
        PictureFormat::Jpeg => ImageKind::Jpeg,
        PictureFormat::Gif => ImageKind::Gif,
        PictureFormat::Bmp => ImageKind::Bmp,
        PictureFormat::Tiff => ImageKind::Tiff,
        PictureFormat::Emf => ImageKind::Emf,
        PictureFormat::Wmf => ImageKind::Wmf,
        PictureFormat::Pict => ImageKind::Pict,
        PictureFormat::Svg => ImageKind::Svg,
        _ => ImageKind::Other,
    }
}

/// The model's name for a picture encoding.
pub(super) const fn picture_format(kind: ImageKind) -> PictureFormat {
    match kind {
        ImageKind::Png => PictureFormat::Png,
        ImageKind::Jpeg => PictureFormat::Jpeg,
        ImageKind::Gif => PictureFormat::Gif,
        ImageKind::Bmp => PictureFormat::Bmp,
        ImageKind::Tiff => PictureFormat::Tiff,
        ImageKind::Emf => PictureFormat::Emf,
        ImageKind::Wmf => PictureFormat::Wmf,
        ImageKind::Pict => PictureFormat::Pict,
        ImageKind::Svg => PictureFormat::Svg,
        _ => PictureFormat::Other,
    }
}
