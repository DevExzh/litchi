//! Restore PPT slides with their layouts, titles and first bodies. What a
//! replay places or formats differently follows in later commands.
mod history;
mod losses;
mod placeholder;

use super::{Code, ElementKind, Error, File, FileFormat, Out, Props, Result};
use crate::format::ppt::write::elements::replayed_link;
use crate::transaction::SemanticLimits;
use history::History;
use litchi_ppt::shapes::shape::Shape as _;
use litchi_ppt::shapes::{PlaceholderType as Kind, ShapeEnum};
use litchi_ppt::writer::spec::SlideLayoutType as Layout;
use litchi_ppt::{Presentation, Slide, text_edit::TextRuns};
use losses::{Kept, Loss, Losses};
use placeholder::push;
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
    if let Ok(document) = reader.live_document_ref() {
        losses.document(document);
    }
    let first = out.items.len();
    if let Some(size) = file.replay_size()? {
        history.revision(&[], 0, Some(0));
        out.set("/", size);
    }
    let sized = out.items.get(first).cloned();
    let mut replayed = 0;
    let mut placed = Vec::new();
    let mut commands = Vec::new();
    for index in 0..reader.slide_count() {
        let Some(page) = reader.slide_at(index)? else {
            continue;
        };
        let native = page.layout();
        let layout = native.map_or(Layout::Blank, |l| l.geometry);
        let mut props = Props::new();
        let name = crate::format::ppt::layout::names(layout).0;
        push(&mut props, "layout", name.into());
        if let Some(name) = page.name().filter(|s| !s.is_empty()) {
            if name.encode_utf16().count() <= 8192 && !name.contains('\0') {
                push(&mut props, "name", name);
            } else {
                losses.add(Loss::Name);
            }
        }
        losses.slide(&page);
        let bodies = bodies(reader, &page, index, layout, &mut losses)?;
        for (key, body) in ["title", "text"].into_iter().zip(&bodies) {
            if let Some(text) = body.as_ref().and_then(|body| body.text.as_deref()) {
                push(&mut props, key, text.replace('\r', "\n"));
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
        let item = out.items.len();
        out.add("/", ElementKind::Slide, props);
        replayed += 1;
        if native.is_some_and(|l| !l.master_background) {
            match background(source, index + 1)? {
                Some(value) => commands.push((
                    replayed,
                    format!("/slide[{replayed}]"),
                    value,
                    Kept::Background,
                )),
                None => losses.add(Loss::Background),
            }
        }
        for (slot, body) in bodies.into_iter().enumerate() {
            let Some(body) = body else {
                continue;
            };
            if !added[slot] {
                losses.add(Loss::Shapes);
                continue;
            }
            let format = match body.runs.filter(|_| body.text.is_some()) {
                Some(runs) => {
                    if !runs.links().is_empty() {
                        losses.add(Loss::Links);
                    }
                    placeholder::format(reader, &page, &runs)?
                },
                None => None,
            };
            placed.push(placeholder::Placed {
                slide: replayed,
                slot,
                layout,
                bounds: body.bounds,
                format,
                item,
                path: format!("/slide[{replayed}]/shape[{}]", slot + 1),
                hidden: body.hidden,
                look: body.look,
                link: body.link,
            });
        }
    }
    let probe = placeholder::Probe::new(out, sized, &placed)?;
    if !probe.same_design(reader)? {
        losses.add(Loss::Design);
    }
    let room = SemanticLimits::default().max_operations();
    // Names, visibility and wrapping come first, and hidden placeholders
    // before the others, so that hidden text is hidden or left out.
    for hidden in [true, false] {
        for place in &mut placed {
            if place.hidden != hidden || place.look.is_empty() {
                continue;
            }
            let bytes = 64 + 2 * placeholder::text_bytes(&place.look);
            if out.items.len() < room && history.revision(&[place.slide], bytes, None) {
                out.set(&place.path, std::mem::take(&mut place.look));
                continue;
            }
            losses.exceed(Kept::Look, 1);
            if hidden {
                losses.add(Loss::Hidden);
                place.empty(&mut out.items[place.item]);
            }
        }
    }
    // Consecutive placements share one revision. Each background, text
    // format and link takes one of its own.
    let moved = probe.moved(&placed);
    if !moved.is_empty() {
        let slides: Vec<_> = moved.iter().map(|(slide, ..)| *slide).collect();
        if out.items.len() + moved.len() <= room && history.revision(&slides, 0, None) {
            for (_, path, props, _) in moved {
                out.set(&path, props);
            }
        } else {
            losses.exceed(Kept::Position, moved.len());
        }
    }
    if !probe.formatted(&placed, &mut commands)? {
        losses.add(Loss::Formatting);
    }
    for place in placed {
        if let Some(link) = place.link {
            // The dump may lack the slide that a link jumps to.
            if replayed < reader.slide_count() {
                losses.add(Loss::Links);
            } else {
                commands.push((place.slide, place.path, link, Kept::Link));
            }
        }
    }
    for (slide, path, props, kept) in commands {
        let text = match kept {
            Kept::Format => Some(64),
            // The hyperlink object, with its address three times in UTF-16.
            Kept::Link => Some(256 + 6 * placeholder::text_bytes(&props)),
            _ => None,
        };
        if out.items.len() < room && history.revision(&[slide], 64, text) {
            out.set(&path, props);
        } else {
            losses.exceed(kept, 1);
        }
    }
    losses.warn(out);
    file.check_source()
}

/// The first title or body placeholder of a slide.
struct Body {
    bounds: placeholder::Bounds,
    /// The text, unless it is empty or does not fit in a text atom.
    text: Option<String>,
    runs: Option<Arc<TextRuns>>,
    hidden: bool,
    look: Props<'static>,
    link: Option<Props<'static>>,
}

fn bodies(
    reader: &Presentation,
    page: &Slide<'_>,
    index: usize,
    layout: Layout,
    losses: &mut Losses,
) -> Result<[Option<Body>; 2]> {
    let mut bodies: [Option<Body>; 2] = [None, None];
    let drawing = page.officeart_drawing().ok().flatten();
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
        let native = drawing
            .iter()
            .flat_map(|drawing| drawing.shapes())
            .find(|native| native.id() == shape.id());
        let mut hidden = false;
        let mut look = Props::new();
        let mut link = None;
        if let Some(native) = native {
            let vertical = matches!(
                p.placeholder_type(),
                Kind::VerticalTextTitle | Kind::VerticalTextBody
            );
            if placeholder::altered(native, vertical) || slot == 0 && bodies[1].is_some() {
                losses.add(Loss::Appearance);
            }
            let click = reader.shape_click(index, shape.id()).ok().flatten();
            if let Some(click) = &click
                && let Some(text) = replayed_link(&click.target, reader.slide_count())
            {
                let mut props = Props::new();
                push(&mut props, "link", text);
                if let Some(tooltip) = &click.tooltip {
                    push(&mut props, "tooltip", tooltip.clone());
                }
                link = Some(props);
            }
            if let Some(client) = native.client_data() {
                losses.client(client.data(), link.is_some());
            }
            (hidden, look) = placeholder::look(shape, native, losses);
        } else {
            losses.add(Loss::Appearance);
        }
        if bodies[slot].is_some() || layout == Layout::BigObject {
            if !text.is_empty() || !look.is_empty() || link.is_some() {
                losses.add(Loss::Text);
            }
            continue;
        }
        let fits = history::fits(text);
        if !fits {
            losses.add(Loss::Text);
        }
        bodies[slot] = Some(Body {
            bounds: p.bounds(),
            text: (fits && !text.is_empty()).then(|| text.to_owned()),
            runs,
            hidden,
            look,
            link,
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
            push(&mut props, "background", value);
            found = true;
        } else if prop.key() == "background.alpha" && prop.to_string() != "100" {
            push(&mut props, "background.alpha", prop.to_string());
        }
    }
    Ok(found.then_some(props))
}
