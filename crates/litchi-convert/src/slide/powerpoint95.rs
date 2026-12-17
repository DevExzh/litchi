//! Reads a `PowerPoint` 95 presentation into the neutral model.
//!
//! The reader decodes the text of each slide's placeholders and text boxes,
//! their rectangles and the notes pages
//! ([`litchi_ppt::powerpoint95`]). Each text becomes a placeholder or a text
//! box on its slide, positioned by its rectangle when the rectangle lies on
//! the slide and by its layout otherwise; the notes become the slide's
//! notes. One master carries a title layout and a title-and-content layout.
//! Paragraph styles, colors, pictures, embedded objects, drawings without text, the
//! source masters, backgrounds, slide-show settings and field values are not
//! preserved and are recorded as findings.

use litchi_core::FileFormat;
use litchi_ppt::powerpoint95::{Bounds, Presentation, ShapeText, SlideSize, TextRole};

use super::model::{
    Autofit, Deck, Layout, LayoutRole, Master, Paragraph, Placeholder, PlaceholderKind, Run,
    RunProps, Shape, ShapeKind, Slide, TextBody, Xfrm,
};
use super::ppt_read::{master_to_emu, role_name};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder, ShapeContainer};

/// The placement identifier of a centred title on a title slide.
const CENTRE_TITLE: u8 = 15;
/// The placement identifier of a subtitle on a title slide.
const SUBTITLE: u8 = 16;

/// The layouts of the one master, by slide kind.
const TITLE_LAYOUT: usize = 0;
const CONTENT_LAYOUT: usize = 1;

/// A rectangle as fractions of the slide, in thousandths: left, top, width,
/// height. These are the default placeholder rectangles `PowerPoint` 95
/// writes on its masters.
type Frame = [i64; 4];
const TITLE_FRAME: Frame = [75, 89, 850, 167];
const BODY_FRAME: Frame = [75, 289, 850, 600];
const CENTRE_TITLE_FRAME: Frame = [75, 333, 850, 167];
const SUBTITLE_FRAME: Frame = [150, 567, 700, 256];

/// Reads `source`, recording what the model leaves out and counting what
/// it holds.
pub(super) fn read(
    source: &Presentation,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<Deck> {
    let size = source.slide_size();
    let width = master_to_emu(i64::from(size.width));
    let height = master_to_emu(i64::from(size.height));
    let (width, height) = if width > 0 && height > 0 {
        recorder.converted(Category::SlideSize, 1);
        (width, height)
    } else {
        recorder.degraded(
            Category::SlideSize,
            Location::Document,
            Reason::UnreadableSource,
        )?;
        (9_144_000, 6_858_000)
    };
    let mut deck = Deck {
        width,
        height,
        first_slide_number: 1,
        masters: vec![master(width, height)],
        ..Deck::default()
    };
    recorder.degraded(
        Category::MastersLayouts,
        Location::Document,
        Reason::NotYetSupported,
    )?;
    let metadata = source.metadata();
    if metadata.has_data() {
        deck.metadata = Some(metadata.clone());
        recorder.converted(Category::Metadata, 1);
    }

    deck.slides.reserve_exact(source.slide_count());
    let mut has_text = false;
    for (index, slide) in source.slides().iter().enumerate() {
        let mut shapes = Vec::with_capacity(slide.texts().len());
        let mut next_id = 2_u32;
        let mut body_index = 0_u32;
        let title_slide = slide
            .texts()
            .iter()
            .any(|text| text.placement() == Some(CENTRE_TITLE));
        for (position, text) in slide.texts().iter().enumerate() {
            let location = Location::Shape {
                container: ShapeContainer::Slide(index),
                index: position,
            };
            let (placeholder, frame) = placeholder_of(text, &mut body_index);
            let mut shape = Shape::new(
                next_id,
                ShapeKind::Shape {
                    text_box: placeholder.is_none(),
                },
            );
            next_id = next_id.saturating_add(1);
            shape.placeholder = placeholder;
            shape.xfrm = Some(
                match text.bounds().filter(|bounds| bounds.is_within(size)) {
                    Some(bounds) => xfrm(bounds, size),
                    None => {
                        // The layout's rectangle for the placeholder; a text box
                        // is placed where the body placeholder is.
                        recorder.degraded(Category::Shapes, location, Reason::Approximated)?;
                        frame_xfrm(frame, width, height)
                    },
                },
            );
            if !text.text().trim().is_empty() {
                has_text = true;
                recorder.converted(Category::Text, 1);
            }
            if holds_field(text.text()) {
                recorder.degraded(Category::Fields, location, Reason::NotYetSupported)?;
            }
            shape.text = Some(body(text, target));
            if target != FileFormat::Odp {
                recorder.converted(Category::CharacterFormatting, text.run_count() as u64);
            }
            recorder.converted(Category::Shapes, 1);
            if placeholder.is_some() {
                recorder.converted(Category::Placeholders, 1);
            }
            shapes.push(shape);
        }
        for _ in slide.texts().len()..slide.shape_count() {
            recorder.dropped(
                Category::Shapes,
                Location::Slide { slide: index },
                Reason::NotYetSupported,
            )?;
        }
        if slide.notes().iter().any(|text| holds_field(text.text())) {
            recorder.degraded(
                Category::Fields,
                Location::NotesPage { slide: index },
                Reason::NotYetSupported,
            )?;
        }
        let mut notes = None;
        for text in slide.notes().iter().filter(|s| !s.text().trim().is_empty()) {
            let page: &mut TextBody = notes.get_or_insert_with(TextBody::default);
            page.paragraphs.extend(body(text, target).paragraphs);
            if target != FileFormat::Odp {
                recorder.converted(Category::CharacterFormatting, text.run_count() as u64);
            }
            has_text = true;
        }
        if notes.is_some() {
            recorder.converted(Category::SpeakerNotes, 1);
        }
        deck.slides.push(Slide {
            master: 0,
            layout: Some(if title_slide {
                TITLE_LAYOUT
            } else {
                CONTENT_LAYOUT
            }),
            shapes,
            notes,
            ..Slide::default()
        });
    }

    if has_text {
        // Color, baseline and effects are outside the basic run projection.
        if target == FileFormat::Odp {
            recorder.dropped(
                Category::CharacterFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        } else {
            recorder.degraded(
                Category::CharacterFormatting,
                Location::Document,
                Reason::Approximated,
            )?;
        }
        recorder.dropped(
            Category::ParagraphFormatting,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    for index in 0..source.picture_count() {
        recorder.dropped(
            Category::Images,
            Location::Image { index },
            Reason::NotYetSupported,
        )?;
    }
    for _ in 0..source.embedded_object_count() {
        recorder.dropped(
            Category::EmbeddedObjects,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    if !source.slides().is_empty() {
        for category in [Category::Backgrounds, Category::Transitions] {
            recorder.dropped(category, Location::Document, Reason::NotYetSupported)?;
        }
    }
    Ok(deck)
}

/// Whether `text` holds a field: `PowerPoint` stores the slide number or
/// the date as a `*` standing alone, whose value is not decoded, so the
/// character is carried as is.
fn holds_field(text: &str) -> bool {
    text.split(|character: char| character.is_whitespace())
        .any(|word| word == "*")
}

/// The placeholder a text takes and the layout rectangle it falls back to.
fn placeholder_of(text: &ShapeText, body_index: &mut u32) -> (Option<Placeholder>, Frame) {
    let (kind, frame) = match (text.role(), text.placement()) {
        (TextRole::Title, Some(CENTRE_TITLE)) => (PlaceholderKind::CenterTitle, CENTRE_TITLE_FRAME),
        (TextRole::Title, _) => (PlaceholderKind::Title, TITLE_FRAME),
        (TextRole::Body, Some(SUBTITLE)) => (PlaceholderKind::SubTitle, SUBTITLE_FRAME),
        (TextRole::Body, _) => (PlaceholderKind::Body, BODY_FRAME),
        _ => return (None, BODY_FRAME),
    };
    // The layouts number their placeholders as the slides do: the title 0,
    // the subtitle 1 and the bodies from 1.
    let index = match kind {
        PlaceholderKind::Body => {
            *body_index += 1;
            *body_index
        },
        PlaceholderKind::SubTitle => 1,
        _ => 0,
    };
    (Some(Placeholder { kind, index }), frame)
}

/// A rectangle from the slide centre, in EMUs from the slide's top left.
fn xfrm(bounds: Bounds, size: SlideSize) -> Xfrm {
    // Each edge is converted on its own, so a rectangle on the slide edge
    // stays on the slide after rounding.
    let edge = |value: i32, extent: i32| master_to_emu(i64::from(value) + i64::from(extent) / 2);
    let (left, right) = (
        edge(bounds.left, size.width),
        edge(bounds.right, size.width),
    );
    let (top, bottom) = (
        edge(bounds.top, size.height),
        edge(bounds.bottom, size.height),
    );
    Xfrm {
        x: left,
        y: top,
        cx: right - left,
        cy: bottom - top,
        ..Xfrm::default()
    }
}

fn frame_xfrm(frame: Frame, width: i64, height: i64) -> Xfrm {
    Xfrm {
        x: width * frame[0] / 1000,
        y: height * frame[1] / 1000,
        cx: width * frame[2] / 1000,
        cy: height * frame[3] / 1000,
        ..Xfrm::default()
    }
}

/// Split styles across paragraphs and soft breaks in one forward pass.
fn body(shape: &ShapeText, target: FileFormat) -> TextBody {
    let mut body = TextBody::default();
    body.props.autofit = Some(Autofit::Normal);
    body.paragraphs.reserve_exact(
        shape
            .text()
            .as_bytes()
            .iter()
            .filter(|&&b| b == b'\n')
            .count()
            + 1,
    );
    let mut paragraph = Paragraph::default();
    let mut append = |text: &str, mut props: RunProps| {
        let mut left = text.len();
        for piece in text.split_inclusive(['\n', '\x0b']) {
            left -= piece.len();
            let content = piece.trim_end_matches(['\n', '\x0b']);
            if !content.is_empty() {
                if let Some(previous) = paragraph.runs.last_mut()
                    && !previous.line_break
                    && previous.props == props
                {
                    previous.text.push_str(content);
                } else {
                    if paragraph.runs.is_empty() {
                        paragraph.runs.reserve_exact(1);
                    }
                    paragraph.runs.push(Run {
                        text: content.to_owned(),
                        // Move the typeface into the final run. Only a split
                        // paragraph or a following soft break needs a copy.
                        props: if left == 0 && !piece.ends_with('\x0b') {
                            std::mem::take(&mut props)
                        } else {
                            props.clone()
                        },
                        line_break: false,
                        field: None,
                    });
                }
            }
            if piece.ends_with('\x0b') {
                if paragraph.runs.is_empty() {
                    paragraph.runs.reserve_exact(1);
                }
                paragraph.runs.push(Run {
                    text: String::new(),
                    props: props.clone(),
                    line_break: true,
                    field: None,
                });
            } else if piece.ends_with('\n') {
                body.paragraphs.push(std::mem::take(&mut paragraph));
            }
        }
    };
    if target == FileFormat::Odp || shape.run_count() == 0 {
        append(shape.text(), RunProps::default());
    } else {
        for run in shape.character_runs() {
            append(
                &shape.text()[run.range()],
                RunProps {
                    bold: run.bold().then_some(true),
                    italic: run.italic().then_some(true),
                    underline: run.underline().then_some(true),
                    size: run.font_size().map(|points| u32::from(points) * 100),
                    // Dingbat glyphs have already been decoded to Unicode.
                    latin: run
                        .font_name()
                        .filter(|name| {
                            !matches!(*name, "Monotype Sorts" | "Wingdings" | "Zapf Dingbats")
                        })
                        .map(str::to_owned),
                    ..RunProps::default()
                },
            );
        }
    }
    body.paragraphs.push(paragraph);
    body
}

/// A placeholder shape of `kind` at `frame`, with no text.
fn frame_placeholder(
    id: u32,
    kind: PlaceholderKind,
    index: u32,
    frame: Frame,
    size: (i64, i64),
) -> Shape {
    let mut shape = Shape::new(id, ShapeKind::Shape { text_box: false });
    shape.placeholder = Some(Placeholder { kind, index });
    shape.xfrm = Some(frame_xfrm(frame, size.0, size.1));
    shape
}

/// The one master: title and body placeholders at the default rectangles,
/// with a title layout and a title-and-content layout.
fn master(width: i64, height: i64) -> Master {
    let size = (width, height);
    let layout = |role: LayoutRole, shapes: Vec<Shape>| Layout {
        hide_master_shapes: false,
        name: Some(role_name(role).to_owned()),
        role,
        shapes,
        background: None,
    };
    Master {
        shapes: vec![
            frame_placeholder(2, PlaceholderKind::Title, 0, TITLE_FRAME, size),
            frame_placeholder(3, PlaceholderKind::Body, 1, BODY_FRAME, size),
        ],
        layouts: vec![
            layout(
                LayoutRole::Title,
                vec![
                    frame_placeholder(2, PlaceholderKind::CenterTitle, 0, CENTRE_TITLE_FRAME, size),
                    frame_placeholder(3, PlaceholderKind::SubTitle, 1, SUBTITLE_FRAME, size),
                ],
            ),
            layout(
                LayoutRole::TitleAndContent,
                vec![
                    frame_placeholder(2, PlaceholderKind::Title, 0, TITLE_FRAME, size),
                    frame_placeholder(3, PlaceholderKind::Body, 1, BODY_FRAME, size),
                ],
            ),
        ],
        ..Master::default()
    }
}

#[cfg(test)]
mod tests {
    use super::holds_field;

    #[test]
    fn a_standalone_star_is_a_field_and_a_star_inside_a_word_is_not() {
        assert!(holds_field("*"));
        assert!(holds_field("Page *"));
        assert!(holds_field("Slide\u{b}*"));
        assert!(!holds_field("ST*270*123456~NM1"));
        assert!(!holds_field("no field"));
    }
}
