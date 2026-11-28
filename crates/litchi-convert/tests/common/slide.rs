//! Snapshots of PPT and PPTX presentations: slide text in slide order, and
//! a per-slide structural summary read with the leaf crates alone.

use litchi_convert::FileFormat;

use super::{Block, Snapshot, normalize};

/// The snapshot of a PPT or PPTX presentation.
pub(crate) fn snapshot(bytes: &[u8], format: FileFormat) -> Snapshot {
    let deck = summarize(bytes, format);
    let mut blocks = Vec::new();
    for slide in &deck.slides {
        blocks.push(Block::Slide(slide.text.clone()));
        if !slide.notes.is_empty() {
            blocks.push(Block::Notes(slide.notes.clone()));
        }
    }
    Snapshot { blocks }
}

/// One shape's kind as both formats can name it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub(crate) enum ShapeClass {
    /// A shape or text box.
    Shape,
    /// A picture, or a frame shown as one.
    Picture,
    /// A table.
    Table,
    /// A group.
    Group,
    /// A line or connector.
    Line,
    /// Anything else.
    Other,
}

/// What a slide holds, as both formats can state it.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct SlideSummary {
    /// Normalized slide text.
    pub(crate) text: String,
    /// Normalized speaker notes.
    pub(crate) notes: String,
    /// Top-level shapes by class.
    pub(crate) shapes: Vec<ShapeClass>,
    /// Text-bearing shapes with explicit bounds: (normalized text, x, y,
    /// width, height) in EMUs.
    pub(crate) text_frames: Vec<(String, i64, i64, i64, i64)>,
    /// Number of comments.
    pub(crate) comments: usize,
    /// Whether the slide has a transition effect.
    pub(crate) transition: bool,
    /// The transition effect family, as PresentationML names it.
    pub(crate) effect: Option<String>,
    /// Whether the slide is hidden.
    pub(crate) hidden: bool,
}

impl SlideSummary {
    /// The number of top-level shapes of `class`.
    pub(crate) fn count(&self, class: ShapeClass) -> usize {
        self.shapes.iter().filter(|shape| **shape == class).count()
    }
}

/// The summary of a whole presentation.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct DeckSummary {
    /// Slide width and height in EMUs.
    pub(crate) size: (i64, i64),
    /// Slides in order.
    pub(crate) slides: Vec<SlideSummary>,
}

/// Reads the summary of a PPT or PPTX presentation.
pub(crate) fn summarize(bytes: &[u8], format: FileFormat) -> DeckSummary {
    match format {
        FileFormat::Ppt => ppt(bytes),
        FileFormat::Pptx => pptx(bytes),
        other => panic!("{other:?} is not a presentation format"),
    }
}

fn ppt(bytes: &[u8]) -> DeckSummary {
    use litchi_ppt::shapes::Shape as _;
    use litchi_ppt::shapes::ShapeEnum;

    let package = litchi_ppt::Package::from_bytes(bytes).expect("PPT opens");
    let presentation = package.presentation().expect("PPT presentation");
    let size = presentation
        .document_atom()
        .ok()
        .flatten()
        .map_or((0, 0), |atom| {
            (
                i64::from(atom.slide_size.width) * 3175 / 2,
                i64::from(atom.slide_size.height) * 3175 / 2,
            )
        });
    let mut slides = Vec::new();
    for slide in presentation.slides().expect("PPT slides") {
        let mut summary = SlideSummary {
            text: normalize(slide.text().expect("PPT slide text")),
            notes: slide
                .speaker_notes()
                .ok()
                .flatten()
                .and_then(|notes| notes.text().ok().map(normalize))
                .unwrap_or_default(),
            comments: slide.comments().map(|comments| comments.len()).unwrap_or(0),
            transition: slide.transition().ok().flatten().is_some_and(|transition| {
                transition.transition_type != litchi_ppt::transition::TransitionType::None
            }),
            effect: slide
                .transition()
                .ok()
                .flatten()
                .filter(|transition| {
                    transition.transition_type != litchi_ppt::transition::TransitionType::None
                })
                .map(|transition| {
                    let name = format!("{:?}", transition.transition_type).to_lowercase();
                    match name.as_str() {
                        "uncover" => "pull".to_owned(),
                        "randombars" => "randombar".to_owned(),
                        "checkerboard" => "checker".to_owned(),
                        "alphafade" => "fade".to_owned(),
                        "box" => "zoom".to_owned(),
                        _ => name,
                    }
                }),
            hidden: slide.timing().is_some_and(|timing| timing.hidden),
            ..SlideSummary::default()
        };
        for shape in slide.shapes().expect("PPT shapes") {
            let class = match shape {
                ShapeEnum::Picture(_) => ShapeClass::Picture,
                ShapeEnum::Table(_) => ShapeClass::Table,
                ShapeEnum::Group(_) => ShapeClass::Group,
                ShapeEnum::Line(_) => ShapeClass::Line,
                ShapeEnum::TextBox(_) | ShapeEnum::Placeholder(_) | ShapeEnum::AutoShape(_) => {
                    ShapeClass::Shape
                },
            };
            summary.shapes.push(class);
            let text = normalize(&shape.text().unwrap_or_default());
            let bounds = match shape {
                ShapeEnum::TextBox(value) => Some(value.bounds()),
                ShapeEnum::Placeholder(value) => Some(value.bounds()),
                ShapeEnum::AutoShape(value) => Some(value.bounds()),
                _ => None,
            };
            if let (false, Some((x, y, width, height))) = (text.is_empty(), bounds) {
                // Bounds are in master units, 1587.5 EMUs each.
                let emu = |value: i32| i64::from(value) * 3175 / 2;
                summary
                    .text_frames
                    .push((text, emu(x), emu(y), emu(width), emu(height)));
            }
        }
        slides.push(summary);
    }
    DeckSummary { size, slides }
}

fn pptx(bytes: &[u8]) -> DeckSummary {
    use litchi_pptx::shape::Shape;

    let package = litchi_pptx::Package::from_bytes(bytes).expect("PPTX opens");
    let presentation = package.presentation().expect("PPTX presentation");
    let size = presentation.slide_size().unwrap_or((0, 0));
    let mut slides = Vec::new();
    for slide in presentation.slides().expect("PPTX slides") {
        let comments = slide
            .comment_snapshot()
            .ok()
            .flatten()
            .map_or(0, |comments| comments.len())
            + slide
                .modern_comments()
                .ok()
                .flatten()
                .map_or(0, |list| list.len());
        let mut summary = SlideSummary {
            text: normalize(&slide.text().expect("PPTX slide text")),
            notes: slide
                .notes()
                .ok()
                .flatten()
                .and_then(|notes| notes.text().map(normalize))
                .unwrap_or_default(),
            comments,
            transition: {
                let xml = String::from_utf8_lossy(litchi_opc::Part::blob(slide.part().part()));
                xml.contains("<p:transition") && !xml.contains("<p:transition/>")
            },
            effect: transition_effect(litchi_opc::Part::blob(slide.part().part())),
            hidden: slide.is_hidden().unwrap_or(false),
            ..SlideSummary::default()
        };
        let scene = slide.shapes().expect("PPTX shapes");
        for shape in scene.iter() {
            let class = match shape {
                Shape::Auto(_) => ShapeClass::Shape,
                Shape::Picture(_) | Shape::Ole(_) => ShapeClass::Picture,
                Shape::Table(_) => ShapeClass::Table,
                Shape::Group(_) | Shape::Diagram(_) => ShapeClass::Group,
                Shape::Connector(_) => ShapeClass::Line,
                _ => ShapeClass::Other,
            };
            summary.shapes.push(class);
            let text = normalize(shape.text().unwrap_or_default());
            if let (false, Some(bounds), Shape::Auto(_)) = (text.is_empty(), shape.bounds(), shape)
            {
                summary.text_frames.push((
                    text,
                    bounds.x(),
                    bounds.y(),
                    bounds.width(),
                    bounds.height(),
                ));
            }
        }
        slides.push(summary);
    }
    DeckSummary { size, slides }
}

/// The first effect element inside `p:transition`, lower-cased, skipping
/// sounds and extensions; markup-compatibility branches take the fallback.
fn transition_effect(xml: &[u8]) -> Option<String> {
    let text = String::from_utf8_lossy(xml);
    let start = text
        .find("<mc:Fallback><p:transition")
        .map(|index| index + "<mc:Fallback>".len())
        .or_else(|| text.find("<p:transition"))?;
    let rest = &text[start..];
    let body = &rest[..rest.find("</p:transition>")?];
    body.match_indices("<p:")
        .map(|(index, _)| {
            body[index + 3..]
                .split(|c: char| !c.is_ascii_alphanumeric())
                .next()
                .unwrap_or_default()
                .to_lowercase()
        })
        .find(|name| !matches!(name.as_str(), "sndac" | "extlst" | "transition" | ""))
}
