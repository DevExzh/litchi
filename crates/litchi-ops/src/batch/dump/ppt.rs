//! Restore PPT slides with their layouts, titles and first bodies. What a
//! replay places or formats differently follows in later commands.
mod history;
mod losses;
mod placeholder;

use super::{Code, ElementKind, Error, File, FileFormat, Out, Props, Result};
use crate::{Key, transaction::SemanticLimits};
use history::History;
use litchi_ppt::shapes::shape::Shape as _;
use litchi_ppt::shapes::{PlaceholderType as Kind, ShapeEnum};
use litchi_ppt::writer::spec::SlideLayoutType as Layout;
use litchi_ppt::{Presentation, Slide, text_edit::TextRuns};
use losses::{Loss, Losses};
use std::sync::Arc;

pub(super) fn slides(out: &mut Out, source: &File) -> Result<()> {
    if let Some(error) = crate::format::ppt::powerpoint95_refusal(source, "dumping") {
        return Err(error);
    }
    let File::Ppt(file) = (match source {
        File::Signed(signed) => signed.file(),
        file => file,
    }) else {
        return Err(super::refused(source));
    };
    let reader = file.reader()?;
    let mut history = History::default();
    let mut losses = Losses::default();
    let first = out.items.len();
    if let Some(size) = file.replay_size()? {
        history.revision(0, true);
        out.set("/", size);
    }
    let sized = out.items.get(first).cloned();
    let mut replayed = 0;
    let mut placed = Vec::new();
    let mut backgrounds = Vec::new();
    for index in 0..reader.slide_count() {
        let Some(page) = reader.slide_at(index)? else {
            continue;
        };
        let native = page.layout();
        let layout = native.map_or(Layout::Blank, |l| l.geometry);
        let mut props = Props::new().with(
            Key::wire("layout"),
            crate::format::ppt::layout::names(layout).0,
        );
        if let Some(name) = page.name().filter(|s| !s.is_empty()) {
            if name.encode_utf16().count() <= 8192 && !name.contains('\0') {
                props.push(Key::wire("name"), name);
            } else {
                losses.add(Loss::Name);
            }
        }
        losses.slide(&page);
        let bodies = bodies(&reader, &page, index, layout, &mut losses)?;
        for (key, body) in ["title", "text"].into_iter().zip(&bodies) {
            if let Some(text) = body.as_ref().and_then(|body| body.text.as_deref()) {
                props.push(Key::wire(key), text.replace('\r', "\n"));
            }
        }
        let [has_title, has_body] =
            [0, 1].map(|slot: usize| bodies[slot].as_ref().is_some_and(|b| b.text.is_some()));
        let added = [
            layout != Layout::Blank || has_title || has_body,
            has_body || placeholder::has_body(layout),
        ];
        if !history.admits(&props) || out.items.len() >= SemanticLimits::default().max_operations()
        {
            out.warnings.push(Error::new(
                Code::LimitExceeded,
                "PPT dump stopped before exceeding replay history or batch limits",
            ));
            break;
        }
        out.add("/", ElementKind::Slide, props);
        replayed += 1;
        if native.is_some_and(|l| !l.master_background) {
            match background(source, index + 1)? {
                Some(value) => backgrounds.push((format!("/slide[{replayed}]"), value)),
                None => losses.add(Loss::Background),
            }
        }
        let shapes = page.officeart_drawing().ok().flatten();
        for (slot, body) in bodies.into_iter().enumerate() {
            let Some(body) = body else {
                continue;
            };
            if let Some(shape) = shapes
                .iter()
                .flat_map(|drawing| drawing.shapes())
                .find(|shape| shape.id() == body.id)
                && placeholder::decorated(shape)
            {
                losses.add(Loss::Appearance);
            }
            if !added[slot] {
                continue;
            }
            let format = match body.runs.filter(|_| body.text.is_some()) {
                Some(runs) => {
                    if !runs.links().is_empty() {
                        losses.add(Loss::Links);
                    }
                    placeholder::format(&reader, &page, &runs)?
                },
                None => None,
            };
            placed.push(placeholder::Placed {
                slide: replayed,
                slot,
                layout,
                bounds: body.bounds,
                format,
            });
        }
    }
    let probe = placeholder::Probe::new(sized, &placed)?;
    if !probe.same_design(&reader)? {
        losses.add(Loss::Design);
    }
    // Consecutive placements share one revision. Each background and text
    // format takes one of its own.
    let room = SemanticLimits::default().max_operations();
    let moved = probe.moved(&placed);
    if !moved.is_empty() {
        if out.items.len() + moved.len() <= room && history.revision(moved.len(), false) {
            for (path, props) in moved {
                out.set(&path, props);
            }
        } else {
            losses.add(Loss::Placement);
        }
    }
    let (formats, complete) = probe.formatted(&placed)?;
    if !complete {
        losses.add(Loss::Formatting);
    }
    for (commands, loss, text) in [
        (backgrounds, Loss::Background, false),
        (formats, Loss::Formatting, true),
    ] {
        for (path, props) in commands {
            if out.items.len() < room && history.revision(1, text) {
                out.set(&path, props);
            } else {
                losses.add(loss);
            }
        }
    }
    losses.warn(out);
    file.check_source()
}

/// The first title or body placeholder of a slide.
struct Body {
    id: u32,
    bounds: placeholder::Bounds,
    /// The text, unless it is empty or does not fit in a text atom.
    text: Option<String>,
    runs: Option<Arc<TextRuns>>,
}

fn bodies(
    reader: &Presentation,
    page: &Slide<'_>,
    index: usize,
    layout: Layout,
    losses: &mut Losses,
) -> Result<[Option<Body>; 2]> {
    let mut bodies = [None, None];
    for shape in page.shapes()? {
        let ShapeEnum::Placeholder(p) = shape else {
            losses.add(Loss::Shapes);
            continue;
        };
        let slot = match p.placeholder_type() {
            Kind::Title | Kind::CenterTitle | Kind::VerticalTextTitle => 0,
            Kind::Body | Kind::SubTitle | Kind::VerticalTextBody => 1,
            _ => {
                losses.add(Loss::Shapes);
                continue;
            },
        };
        // The shape reader trims outer white space, the text body does not.
        let runs = reader
            .shared_shape_text_runs(index, shape.id())
            .ok()
            .flatten();
        let text = match &runs {
            Some(runs) => runs.text(),
            None => shape.paragraph_text().unwrap_or_default(),
        };
        if bodies[slot].is_some() || layout == Layout::BigObject {
            if !text.is_empty() {
                losses.add(Loss::Text);
            }
            continue;
        }
        let fits = history::fits(text);
        if !fits {
            losses.add(Loss::Text);
        }
        bodies[slot] = Some(Body {
            id: shape.id(),
            bounds: p.bounds(),
            text: (fits && !text.is_empty()).then(|| text.to_owned()),
            runs,
        });
    }
    Ok(bodies)
}

/// A slide's own background, when `set` can write the value that `get`
/// reports.
fn background(source: &File, number: usize) -> Result<Option<Props<'static>>> {
    let node = source.get(&*format!("/slide[{number}]"))?;
    let mut props = Props::new();
    let mut found = false;
    for prop in node.view().format()? {
        if prop.key() == "background" {
            let value = prop.value().to_string();
            if value == "image" {
                return Ok(None);
            }
            props.push(Key::wire("background"), value);
            found = true;
        } else if prop.key() == "background.alpha" && prop.to_string() != "100" {
            props.push(Key::wire("background.alpha"), prop.to_string());
        }
    }
    Ok(found.then_some(props))
}
