//! Restore PPT slides with their layouts, titles and first bodies, then their
//! shapes and connectors. What a replay places or formats differently follows
//! in later commands.
mod drawings;
mod history;
mod losses;
mod media;
mod notes;
mod ole;
mod pictures;
mod placeholder;
mod tables;
mod timing;

use super::{Code, ElementKind, File, FileFormat, Out, Props, Result};
use crate::format::ppt::{node::shown, styles, write::elements::replayed_link};
use crate::transaction::SemanticLimits;
use drawings::Drawings;
use history::History;
use litchi_ppt::shapes::shape::Shape as _;
use litchi_ppt::shapes::{PlaceholderType as Kind, ShapeEnum};
use litchi_ppt::writer::spec::SlideLayoutType as Layout;
use litchi_ppt::{Presentation, Slide, odraw};
use losses::{Kept, Loss, Losses};
use placeholder::{Command, Placed, push};

fn click_props(
    click: litchi_ppt::hyperlink::Click,
    slides: usize,
    losses: &mut Losses,
) -> Option<Props<'static>> {
    let mut props = Props::new();
    push(
        &mut props,
        "link",
        replayed_link(&click.target, slides)?.into(),
    );
    if let Some(tip) = click.tooltip {
        if matches!(click.target, litchi_ppt::hyperlink::Target::Jump(_)) {
            losses.add(Loss::ScreenTips);
        } else {
            push(&mut props, "tooltip", tip.into());
        }
    }
    Some(props)
}

pub(super) fn slides(out: &mut Out, source: &File) -> Result<()> {
    let start = out.items.len();
    let warnings = out.warnings.len();
    // Even without the group commands, the members themselves can crowd
    // out tables and pictures. Rebuild once without them so every drawing
    // number, link, stack position and connector is recorded in that order.
    if plan(out, source, false)? {
        out.items.truncate(start);
        out.warnings.truncate(warnings);
        plan(out, source, true)?;
    }
    Ok(())
}

fn plan(out: &mut Out, source: &File, skip_groups: bool) -> Result<bool> {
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
    losses.skip_groups = skip_groups;
    let mut grouped_drawings = false;
    let print = reader
        .live_document_ref()
        .ok()
        .filter(|doc| losses.document(doc));
    let first = out.items.len();
    if let Some(size) = file.replay_size()? {
        history.revision(&[], 0, Some(0));
        out.set("/", size);
    }
    let sized = out.items.get(first).cloned();
    let mut replayed = 0;
    let mut placed = Vec::new();
    let mut commands = Vec::new();
    let mut drawings = None;
    let mut tables = tables::Tables::default();
    let mut pictures = pictures::Pictures::default();
    let mut notes = notes::Notes::default();
    let mut timings = timing::Timings::default();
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
                push(&mut props, "name", name.into());
            } else {
                losses.add(Loss::Name);
            }
        }
        let (has_notes, timing) = losses.slide(&page);
        let mut bodies = bodies(
            reader,
            &page,
            index,
            layout,
            replayed + 1,
            &mut losses,
            &mut pictures,
        )?;
        let [has_title, has_body] =
            [0, 1].map(|slot: usize| bodies[slot].as_ref().is_some_and(|b| b.text.is_some()));
        let added = [
            layout != Layout::Blank || has_title || has_body,
            has_body || placeholder::has_body(layout),
        ];
        for (key, body) in ["title", "text"].into_iter().zip(&mut bodies) {
            if let Some(text) = body.as_mut().and_then(|body| body.text.take()) {
                push(&mut props, key, text.into());
            }
        }
        if !history.admits(&props) || out.items.len() >= SemanticLimits::default().max_operations()
        {
            let message = "PPT dump stopped before exceeding replay history or batch limits";
            losses::warning(out, Code::LimitExceeded, message.to_owned());
            break;
        }
        let item = out.items.len();
        if let Some(atom) = timing
            && !timings.collect(item, &page, atom)
        {
            losses.add(Loss::Timing);
        }
        out.add("/", ElementKind::Slide, props);
        replayed += 1;
        if has_notes {
            notes.collect(&page, replayed);
        }
        if native.is_some_and(|l| !l.master_background) {
            match background(reader, &page) {
                Some(value) => commands.push((
                    replayed,
                    format!("/slide[{replayed}]"),
                    value,
                    Kept::Background,
                )),
                None => losses.add(Loss::Background),
            }
        }
        let mut has_drawings = false;
        let groups = page
            .shapes()?
            .iter()
            .filter(|s| s.as_group().is_some())
            .count();
        let grouped = groups != 0 && !skip_groups;
        if skip_groups {
            losses.groups += groups;
        }
        grouped_drawings |= grouped;
        let mut restored = 0;
        let mut front = (pictures.on_slide(replayed) || grouped).then(Vec::new);
        for (at, shape) in page.shapes()?.iter().enumerate() {
            if let ShapeEnum::Table(table) = shape {
                if tables.collect(replayed, table, &mut losses)
                    && let Some(order) = &mut front
                {
                    order.push(Some(at));
                }
            } else {
                has_drawings |=
                    (!skip_groups || shape.as_group().is_none()) && drawings::supported(shape);
            }
        }
        let table_count = front.as_ref().map_or(0, Vec::len);
        // Tables are added after the other drawings, in source order.
        if let Some(order) = &mut front {
            order.reverse();
        }
        if has_drawings {
            let drawings = match &mut drawings {
                Some(drawings) => drawings,
                slot => slot.insert(Drawings::new(placeholder::crowded(reader))?),
            };
            let placeholders = drawings::placeholders(layout, added, &bodies);
            let source = (source, reader);
            let before = drawings.group_count();
            drawings.read(
                out,
                source,
                (&page, index),
                replayed,
                &placeholders,
                &mut losses,
                front.as_mut(),
            )?;
            restored = drawings.group_count() - before;
        } else if let Some(order) = &mut front {
            let placeholders = drawings::placeholders(layout, added, &bodies);
            order.extend(placeholders.iter().rev().map(|p| p.map(|p| p.source)));
        }
        if grouped && restored < groups {
            losses::warning(
                out,
                Code::UnsupportedElement,
                format!(
                    "PPT dump cannot rebuild all groups on /slide[{}]. Some members may appear separately or be missing",
                    index + 1
                ),
            );
        }
        if let Some(mut order) = front {
            if grouped && table_count > 0 {
                tables.place(replayed, &mut order, table_count);
            }
            pictures.place(replayed, &order);
        }
        for (slot, body) in bodies.into_iter().enumerate() {
            let Some(mut body) = body else {
                continue;
            };
            if !added[slot] {
                losses.add(Loss::Shapes);
                continue;
            }
            body.item = item;
            placed.push(body);
        }
    }
    let probe = placeholder::Probe::new(out, sized, &placed)?;
    if !probe.same_design(reader)? {
        losses.add(Loss::Design);
    }
    let room = SemanticLimits::default().max_operations();
    // Names, visibility and wrapping come first, and hidden placeholders
    // before the others, so that hidden text is hidden or left out.
    for turn in 0..2 * placed.len() {
        let hidden = turn < placed.len();
        let place = turn % placed.len();
        let place = &mut placed[place];
        if place.hidden != hidden || place.look.is_empty() {
            continue;
        }
        let look = std::mem::take(&mut place.look);
        let look = (place.slide, place.path.clone(), look, Kept::Look);
        if !keep(out, &mut history, &mut losses, look) && hidden {
            losses.add(Loss::Hidden);
            if let Some(props) = &mut out.items[place.item].props {
                props.empty(["title", "text"][place.slot]);
            }
            place.format = None;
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
    if !probe.formatted(&placed, &mut commands, reader)? {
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
    for command in commands {
        keep(out, &mut history, &mut losses, command);
    }
    let (mut complete, mut pending) = match drawings {
        Some(drawings) => drawings.write(out, &mut history, &mut losses, &mut tables),
        None => (true, Vec::new()),
    };
    losses.limited |= !complete;
    // Appending a table or picture never changes earlier drawing numbers.
    // Place the group revisions last in that case, so their growing file
    // snapshots cannot displace tables or their subsequent cell merges.
    // Explicit stacking positions, however, already count a group as one.
    let later = !pending.is_empty() && !tables.restacks() && !pictures.restacks();
    if !later {
        pending = drawings::admit_groups(out, &mut history, pending);
        complete &= pending.is_empty();
    }
    let group_end = out.items.len();
    let tables_complete = tables.write_plain(out, &mut history, &mut losses, complete);
    let objects = pictures.write(
        reader,
        out,
        &mut history,
        &mut losses,
        complete && tables_complete,
    );
    // Reserve metadata, print settings and embedded objects before optional tables.
    if !tables.has_merged() && !later {
        losses.warn(out);
    }
    // Print settings precede metadata so they need no property streams.
    let position = out.items.len();
    super::metadata::emit(out, source, history.total());
    if let Some(doc) = print {
        let mut omitted = false;
        let metadata = out.items.get(position).and_then(|i| i.props.as_ref());
        let count = metadata.map_or(0, Props::len);
        match crate::format::ppt::metadata::replay_print(doc) {
            Ok(Some(props)) if position + count < room && history.revision(&[], 0, Some(13)) => {
                out.set("/", props);
                out.items[position..].rotate_right(1);
                // Metadata admits at most 1 MiB with a 32-fold allowance
                // plus 256 KiB. Only try the replay near that combined bound.
                let limit = SemanticLimits::default().max_snapshot_bytes();
                if count != 0 && history.total().saturating_mul(2).saturating_add(33 << 20) > limit
                {
                    let mut ranks = vec![0; out.items.len()];
                    ranks[position] = 1;
                    super::trial::settle(
                        FileFormat::Ppt,
                        &mut out.items,
                        &mut ranks,
                        true,
                        &|_, _| limit,
                        &mut |_, _, _| omitted = true,
                    );
                }
            },
            Ok(None) => {},
            _ => omitted = true,
        }
        if omitted {
            losses::warning(
                out,
                Code::UnsupportedElement,
                "PPT dump leaves out print settings that cannot be replayed".into(),
            );
        }
    }
    // Keep every accepted print and metadata edit ahead of optional files in
    // the budget. Only the final metadata edit moves past the new frames.
    if !objects.is_empty() {
        let mut omitted = Losses::default();
        let metadata = out
            .items
            .last()
            .is_some_and(|item| item.path.as_deref() == Some("/metadata"));
        let before = out.items.len() - usize::from(metadata);
        objects.write(reader, out, &mut history, &mut omitted, before);
        losses.limited |= omitted.limited;
        omitted.warn(out);
    }
    let crowded = !later && !pending.is_empty();
    if crowded {
        drawings::finish_groups(out, &history, group_end, std::mem::take(&mut pending));
    }
    if tables.has_merged() || later {
        tables.write_merged(out, &mut history, &mut losses, crowded);
        losses.warn(out);
    }
    if later && !losses.limited {
        if !losses.uncertain {
            pending = drawings::admit_groups(out, &mut history, pending);
        }
        drawings::finish_groups(out, &history, out.items.len(), pending);
    }
    notes.write(
        out,
        &mut history,
        replayed,
        losses.limited || losses.uncertain,
    );
    timings.write(out, &history, losses.limited || losses.uncertain);
    file.check_source()?;
    Ok(grouped_drawings && losses.limited)
}

fn stack(
    out: &mut Out,
    history: &mut History,
    slide: usize,
    kind: &str,
    ordinal: usize,
    z: usize,
) -> bool {
    if out.items.len() >= SemanticLimits::default().max_operations()
        || !history.revision(&[slide], 64, None)
    {
        return false;
    }
    let mut props = Props::new();
    push(&mut props, "zorder", z.to_string().into());
    out.set(&format!("/slide[{slide}]/{kind}[{ordinal}]"), props);
    true
}

/// Adds a command of one revision if a replay has room for it, or counts it
/// as left out.
#[inline(never)]
fn keep(out: &mut Out, history: &mut History, losses: &mut Losses, command: Command) -> bool {
    let (slide, path, props, kept) = command;
    let bytes = placeholder::text_bytes(&props);
    let (extra, text) = match kept {
        Kept::Look => (64 + 2 * bytes, None),
        // The text style and a font of the document.
        Kept::Format => (64, Some(160)),
        // The hyperlink object, with its address three times in UTF-16.
        Kept::Link => (64, Some(256 + 6 * bytes)),
        Kept::Position | Kept::Background | Kept::Drawing => (64, None),
    };
    let fits = out.items.len() < SemanticLimits::default().max_operations()
        && history.revision(&[slide], extra, text);
    if fits {
        out.set(&path, props);
    } else {
        losses.exceed(kept, 1);
    }
    fits
}

/// The first title and the first body placeholder of the slide that is
/// number `slide` in a replay. Number 0 is the probe, whose formats show what
/// a text inherits.
fn bodies(
    reader: &Presentation,
    page: &Slide<'_>,
    index: usize,
    layout: Layout,
    slide: usize,
    losses: &mut Losses,
    pictures: &mut pictures::Pictures,
) -> Result<[Option<Placed>; 2]> {
    let mut bodies: [Option<Placed>; 2] = [None, None];
    let drawing = page.officeart_drawing().ok().flatten();
    let frames = std::cell::OnceCell::new();
    let mut defaults = std::collections::HashMap::new();
    for (source, shape) in page.shapes()?.iter().enumerate() {
        if slide != 0 && shape.as_picture().is_some() {
            let native = frames.get_or_init(|| {
                drawing
                    .iter()
                    .flat_map(|art| art.shapes())
                    .map(|s| (s.id(), s))
                    .collect::<std::collections::HashMap<_, _>>()
            });
            let style = native.get(&shape.id()).and_then(|&frame| {
                let master = frame.props().get_int(odraw::prop::Id::ShapeMaster);
                let defaults = defaults
                    .entry(master)
                    .or_insert_with(|| reader.drawing_defaults(page, frame.props()).ok());
                defaults.as_ref().map(|d| (frame, d))
            });
            pictures.collect((slide, index + 1, source), shape, style, losses);
            continue;
        }
        let ShapeEnum::Placeholder(p) = shape else {
            if !matches!(shape, ShapeEnum::Table(_)) && !drawings::supported(shape) {
                losses.add(Loss::Shapes);
            }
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
            link = reader
                .shape_click(index, shape.id())
                .ok()
                .flatten()
                .and_then(|click| click_props(click, reader.slide_count(), losses));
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
        let text = (fits && !text.is_empty()).then(|| text.replace('\r', "\n"));
        let mut format = None;
        if let Some(runs) = &runs {
            if !runs.links().is_empty() {
                losses.add(Loss::Links);
            }
            if text.is_some() {
                format = Some(placeholder::format(reader, page, runs, slide == 0)?);
            } else if runs.runs().iter().any(|run| run.format.masks() != 0)
                || runs.has_paragraph_styles()
                || runs.has_languages()
            {
                // `set` formats text, and a replay has none here.
                losses.add(Loss::Formatting);
            }
        }
        bodies[slot] = Some(Placed {
            id: shape.id(),
            source,
            slide,
            slot,
            layout,
            bounds: p.bounds(),
            text,
            format,
            item: 0,
            path: format!("/slide[{slide}]/shape[{}]", slot + 1),
            hidden,
            look,
            link,
        });
    }
    Ok(bodies)
}

/// A slide's own background, when `set` can write the value that `get`
/// reports.
fn background(reader: &Presentation, page: &Slide<'_>) -> Option<Props<'static>> {
    let fill = reader.local_background(page.persist_id())?;
    let mut props = Props::new();
    for key in ["background", "background.alpha"] {
        let value = styles::background::value(&fill, key).map(shown);
        match value.as_deref() {
            None if key == "background" => return None,
            Some("image") => return None,
            None | Some("100") => {},
            Some(value) => push(&mut props, key, value.to_owned().into()),
        }
    }
    Some(props)
}
