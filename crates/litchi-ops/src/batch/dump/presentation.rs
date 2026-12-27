//! Replay presentations slide by slide, restoring placeholders and shapes.
use super::{
    Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result, children, text,
};

#[cfg(feature = "pptx")]
mod drawings;
#[cfg(feature = "pptx")]
mod history;
#[cfg(feature = "pptx")]
mod links;
#[cfg(feature = "pptx")]
mod runs;
#[cfg(feature = "pptx")]
mod tables;

#[derive(Default)]
struct Omissions {
    paint: bool,
    paragraphs: Option<(String, usize)>,
    #[cfg(feature = "pptx")]
    losses: Vec<drawings::Loss>,
    #[cfg(feature = "pptx")]
    links: Vec<links::Link>,
    #[cfg(feature = "pptx")]
    extras: bool,
    #[cfg(feature = "pptx")]
    rich: bool,
    long_text: Option<(String, usize)>,
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    slides_by_layout(out, root, format, cfg!(feature = "pptx"), true, &[])
}

fn slides_by_layout(
    out: &mut Out,
    root: &Node<'_>,
    format: FileFormat,
    by_type: bool,
    _extras: bool,
    _selected: &[bool],
) -> Result<()> {
    #[cfg(feature = "pptx")]
    let start = (out.items.len(), out.warnings.len());
    #[cfg(feature = "pptx")]
    let mut matched_type = false;
    // The replay target's layouts and the placeholders each instantiates.
    let blank = crate::create(format)?;
    let mut layouts = Vec::new();
    let mut slides = 0_usize;
    let mut skipped = Vec::new();
    let mut omitted = Omissions {
        #[cfg(feature = "pptx")]
        extras: _extras,
        ..Default::default()
    };
    #[cfg(feature = "pptx")]
    let mut slide_numbers = Vec::new();
    #[cfg(feature = "pptx")]
    let mut pictures = crate::format::pptx::Pictures::default();
    #[cfg(feature = "pptx")]
    let mut have_drawings = false;
    #[cfg(feature = "pptx")]
    let mut tables = tables::Tables::default();
    #[cfg(feature = "pptx")]
    let mut animations = Vec::new();
    #[cfg(feature = "pptx")]
    let mut sizes = Vec::new();
    for child in children(root) {
        let child = child?;
        if child.kind() != ElementKind::Slide {
            // Masters, layouts and the theme come with the created deck.
            continue;
        }
        slides += 1;
        #[cfg(feature = "pptx")]
        slide_numbers.push(slides);
        // The layout name may be localized or come from a different
        // template. The slide writer also recognizes PowerPoint layout types.
        let mut layout = String::new();
        let mut kind = String::new();
        for prop in child.view().format()? {
            match prop.key() {
                "layout" => layout = prop.to_string(),
                "layoutType" => {
                    kind = prop.to_string();
                    break;
                },
                _ => {},
            }
        }
        let index = match layouts
            .iter()
            .position(|(name, ty, _, _)| *name == layout && *ty == kind)
        {
            Some(index) => index,
            None => {
                let add = |key: &str| {
                    blank.add(
                        "/",
                        crate::NewNode::wire("slide").prop(crate::Key::wire("layout"), key),
                    )
                };
                let (added, selected) = match add(&layout) {
                    Ok(added) => (added, layout.clone()),
                    Err(_) => {
                        let Some(added) = (by_type && !kind.is_empty())
                            .then(|| add(&kind).ok())
                            .flatten()
                        else {
                            skip(&mut skipped, &child);
                            slides -= 1;
                            #[cfg(feature = "pptx")]
                            if let Some(index) = slide_numbers.last_mut() {
                                *index = 0;
                            }
                            continue;
                        };
                        #[cfg(feature = "pptx")]
                        {
                            matched_type = true;
                        }
                        (added, kind.clone())
                    },
                };
                let slide = added.file.get(&added.path)?;
                let mut types = Vec::new();
                for shape in children(&slide) {
                    let shape = shape?;
                    if matches!(shape.kind(), ElementKind::Title | ElementKind::Placeholder) {
                        types.push((placeholder_type(&shape)?.unwrap_or_default(), false));
                    }
                }
                layouts.push((layout, kind, selected, types));
                layouts.len() - 1
            },
        };
        // Only the occupancy of each placeholder changes between slides.
        let (_, _, layout, placeholders) = &mut layouts[index];
        for (_, used) in placeholders.iter_mut() {
            *used = false;
        }
        #[cfg(feature = "pptx")]
        if child.as_pptx().is_some_and(|slide| slide.has_notes_page()) {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump omitted the speaker notes page on {}",
                        child.positional_path()
                    ),
                )
                .with_format(FileFormat::Pptx)
                .with_property_wire("notes"),
            );
        }
        omitted.paint = false;
        let mut props = shape_props(
            out,
            &mut omitted,
            &child,
            ElementKind::Slide,
            Command::Add,
            &["layout", "name", "hidden"],
        )?;
        #[cfg(feature = "pptx")]
        if let Some(slide) = child.as_pptx()
            && let Some((text, exact)) = slide.replay_transition()?
        {
            let name = crate::Key::wire("transition");
            props = props
                .into_iter()
                .filter(|(key, _)| *key != name)
                .chain(text.map(|text| (name.clone(), text.into())))
                .collect();
            if !exact {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        format!(
                            "dump cannot preserve the transition on {}",
                            child.positional_path()
                        ),
                    )
                    .with_format(FileFormat::Pptx)
                    .with_property_wire("transition"),
                );
            }
        }
        props.push(crate::Key::wire("layout"), layout.clone());
        #[cfg(feature = "pptx")]
        if let Some(slide) = child.as_pptx() {
            let (content, timing) = slide.replay_sizes().unwrap_or_default();
            sizes.push(history::Slide {
                first: out.items.len(),
                content,
                timing,
                effects: 0,
                links: Vec::new(),
                placeholders: 0,
            });
        }
        out.add("/", ElementKind::Slide, props);
        let path = format!("/slide[{slides}]");
        let mut slide_props = out.props(
            &child,
            ElementKind::Slide,
            Command::Set,
            &[
                "layout",
                "notes",
                "transition",
                "background",
                "advanceTime",
                "advanceClick",
                "background.alpha",
                "background.mode",
                "background.scale",
            ],
        )?;
        #[cfg(feature = "pptx")]
        omitted.frame(&child, &mut slide_props, "", format_args!("{path}"));
        if slide_props.get(crate::Key::wire("name")).is_none() {
            // `add` names a new slide; an unnamed source slide gets the
            // empty name, which reads back the same way on every replay.
            slide_props.push(crate::Key::wire("name"), "");
        }
        out.set(&path, slide_props);
        let mut added = Vec::new();
        let mut preceding = 0;
        #[cfg(feature = "pptx")]
        let mut layer = drawings::Siblings::default();
        #[cfg(feature = "pptx")]
        let first_link = omitted.links.len();
        #[cfg(feature = "pptx")]
        let timed = child.as_pptx().is_some_and(|s| s.has_timing());
        #[cfg(feature = "pptx")]
        let mut targets = Vec::new();
        for shape in children(&child) {
            let shape = shape?;
            match shape.kind() {
                ElementKind::Title | ElementKind::Placeholder => {
                    #[cfg(feature = "pptx")]
                    let Some(shape) = omitted.visible(shape)? else {
                        continue;
                    };
                    let kind = placeholder_type(&shape)?.unwrap_or_default();
                    let slot = placeholders
                        .iter()
                        .position(|(existing, used)| !*used && *existing == kind);
                    let Some(slot) = slot else {
                        skip(&mut skipped, &shape);
                        continue;
                    };
                    placeholders[slot].1 = true;
                    preceding += 1;
                    // A placeholder is restored with one text replacement.
                    // Keep only properties supported alongside that text.
                    let mut props = shape_props(
                        out,
                        &mut omitted,
                        &shape,
                        ElementKind::Placeholder,
                        Command::Set,
                        &[
                            "text",
                            "name",
                            "alt",
                            "font.ea",
                            "font.cs",
                            "cap",
                            "highlight",
                            "spacing",
                            "flipH",
                            "flipV",
                            "rotation",
                            "lineSpacing",
                            "spaceBefore",
                            "spaceAfter",
                            "indent",
                            "marginLeft",
                            "marginRight",
                            "direction",
                            "list",
                            "line",
                            "lineWidth",
                            "lang",
                            "kern",
                            "valign",
                            "textDirection",
                            "wrap",
                            "columns",
                            "margin",
                            "autoFit",
                            "fontScale",
                            "lnSpcReduction",
                            "textWarp",
                            "textFill",
                            "textOutline",
                            "textOutline.color",
                            "textOutline.width",
                            "lineDash",
                            "lineCap",
                            "lineJoin",
                            "miterLimit",
                            "cmpd",
                            "lineAlign",
                            "headEnd",
                            "tailEnd",
                        ],
                    )?;
                    // A placeholder inherits its transform from the layout;
                    // the PPTX writer sets geometry only on a complete local
                    // transform.
                    const GEOMETRY: [&str; 4] = ["x", "y", "width", "height"];
                    if props
                        .iter()
                        .any(|(key, _)| GEOMETRY.contains(&key.as_str()))
                    {
                        props = props
                            .iter()
                            .filter(|(key, _)| !GEOMETRY.contains(&key.as_str()))
                            .map(|(key, value)| (key.clone(), value.clone()))
                            .collect();
                        out.warnings.push(Error::new(
                            Code::UnsupportedProperty,
                            format!(
                                "dump dropped the geometry of the {} at {}: a placeholder's geometry is not writable",
                                shape.kind(),
                                shape.positional_path()
                            ),
                        ).with_property_wire("x"));
                    }
                    let text = shape_text(&shape, &mut omitted.long_text)?;
                    #[cfg(feature = "pptx")]
                    let (start, mut text) = (out.items.len(), text);
                    #[cfg(feature = "pptx")]
                    runs::shape(
                        out,
                        &mut omitted,
                        &shape,
                        &mut props,
                        &mut text,
                        (&path, slot + 1),
                        format_args!("{path}"),
                    );
                    #[cfg(feature = "pptx")]
                    if let Some(id) = shape.as_pptx().and_then(|s| s.shape()?.view().id()) {
                        targets.push((id, slot, text.split_terminator('\n').count()));
                    }
                    if !text.is_empty() {
                        props.push(crate::Key::wire("text"), text);
                    }
                    #[cfg(feature = "pptx")]
                    let edits = out.items.len() - start;
                    out.set(&format!("{path}/shape[{}]", slot + 1), props);
                    #[cfg(feature = "pptx")]
                    out.items[start..].rotate_left(edits);
                },
                ElementKind::Shape => added.push((shape, preceding)),
                #[cfg(feature = "pptx")]
                ElementKind::Connector
                | ElementKind::Group
                | ElementKind::Picture
                | ElementKind::Table
                    if shape.as_pptx().is_some() =>
                {
                    layer.connected |= shape.kind() == ElementKind::Connector;
                    added.push((shape, preceding))
                },
                _ => skip(&mut skipped, &shape),
            }
        }
        // The created slide's placeholders the source slide lacks.
        for (slot, (_, used)) in placeholders.iter().enumerate().rev() {
            if !used {
                out.remove(&format!("{path}/shape[{}]", slot + 1));
            }
        }
        let placeholders_kept = placeholders.iter().filter(|(_, used)| *used).count();
        #[cfg(feature = "pptx")]
        let mut count = placeholders_kept;
        #[cfg(feature = "pptx")]
        for (_, slot, _) in &mut targets {
            *slot = placeholders[..=*slot]
                .iter()
                .filter(|(_, used)| *used)
                .count();
        }
        #[cfg(feature = "pptx")]
        let slots = targets.len();
        #[cfg(feature = "pptx")]
        let mut picture_count = 0;
        #[cfg(feature = "pptx")]
        let mut table_count = 0;
        #[cfg(not(feature = "pptx"))]
        let added = added
            .into_iter()
            .enumerate()
            .map(|(i, (shape, _))| (shape, placeholders_kept + i + 1));
        #[cfg(feature = "pptx")]
        if let Some(slide) = sizes.last_mut() {
            slide.placeholders = placeholders.len();
        }
        for (shape, _before) in added {
            #[cfg(feature = "pptx")]
            let Some(shape) = omitted.visible(shape)? else {
                continue;
            };
            #[cfg(feature = "pptx")]
            if shape.kind() != ElementKind::Table
                && shape.as_pptx().is_some()
                && !drawings::has_frame(&shape)
            {
                skip(&mut skipped, &shape);
                continue;
            }
            #[cfg(feature = "pptx")]
            if !_extras
                && matches!(
                    shape.kind(),
                    ElementKind::Picture | ElementKind::Group | ElementKind::Connector
                )
            {
                omitted.note(&shape, "batch limits");
                continue;
            }
            // Every retained drawing occupies one slot. The shape path counts
            // text boxes and placeholders only, independently of other frames.
            #[cfg(feature = "pptx")]
            let _before = if !_extras && _before < placeholders_kept {
                // Reordering breaks up adjacent box additions. Keep the
                // boxes in one splice if individual patches would overflow.
                omitted.note(&shape, "drawing order exceeds batch limits");
                placeholders_kept
            } else {
                _before
            };
            #[cfg(feature = "pptx")]
            let ordinal = count - placeholders_kept + _before + 1;
            #[cfg(not(feature = "pptx"))]
            let ordinal = _before;
            #[cfg(feature = "pptx")]
            let order = (_before < placeholders_kept)
                .then_some((ordinal + picture_count + table_count + layer.drawings()) as i64);
            #[cfg(feature = "pptx")]
            if matches!(shape.kind(), ElementKind::Group | ElementKind::Connector) {
                let start = out.items.len();
                let links = omitted.links.len();
                let done = if shape.kind() == ElementKind::Group {
                    layer
                        .group(
                            out,
                            &shape,
                            &path,
                            count,
                            count - placeholders_kept + picture_count + table_count,
                            &mut omitted,
                        )
                        .unwrap_or(false)
                } else {
                    layer.connector(out, &shape, &path, &mut omitted).is_ok()
                };
                if done {
                    drawings::place(out, order);
                    have_drawings = true;
                } else {
                    out.items.truncate(start);
                    omitted.links.truncate(links);
                    skip(&mut skipped, &shape);
                }
                continue;
            }
            #[cfg(feature = "pptx")]
            if shape.kind() == ElementKind::Picture {
                let address = format!("{path}/picture[{}]", picture_count + 1);
                let picture = shape.as_pptx();
                let props = out.props(
                    &shape,
                    ElementKind::Picture,
                    Command::Add,
                    &["zorder", "cropLeft", "cropTop", "cropRight", "cropBottom"],
                );
                if let Ok(mut props) = props
                    && drawings::picture(&shape, &mut props, &mut omitted).is_some()
                    && let Some(source) =
                        picture.and_then(|node| node.picture_source(&mut pictures, &address))
                {
                    omitted.frame(&shape, &mut props, "", format_args!("{address}"));
                    props.push(crate::Key::wire("src"), source);
                    out.add(&path, ElementKind::Picture, props);
                    drawings::place(out, order);
                    picture_count += 1;
                    layer.record(&shape, picture_count);
                    have_drawings = true;
                } else {
                    skip(&mut skipped, &shape);
                }
                continue;
            }
            #[cfg(feature = "pptx")]
            if shape.kind() == ElementKind::Table {
                let start = out.items.len();
                if tables.push(out, &shape, &path, table_count + 1, _selected) {
                    if let Some(order) = order
                        && let Some(props) = &mut out.items[start].props
                    {
                        props.push(crate::Key::wire("zorder"), order);
                    }
                    table_count += 1;
                    layer.record(&shape, table_count);
                }
                continue;
            }
            #[cfg(not(feature = "pptx"))]
            let order = None;
            let _paragraphs = add_shape(
                out,
                &mut omitted,
                &shape,
                &path,
                ordinal,
                order,
                (&path, ordinal),
            )?;
            #[cfg(feature = "pptx")]
            layer.record(&shape, ordinal);
            #[cfg(feature = "pptx")]
            {
                count += 1;
                if order.is_some() {
                    have_drawings = true;
                    for (_, slot, _) in &mut targets[..slots] {
                        if *slot >= ordinal {
                            *slot += 1;
                        }
                    }
                }
                if timed && let Some(id) = shape.as_pptx().and_then(|s| s.shape()?.view().id()) {
                    targets.push((id, ordinal, _paragraphs));
                }
            }
        }
        #[cfg(feature = "pptx")]
        {
            for link in &mut omitted.links[first_link..] {
                link.placeholders(&targets[..slots]);
            }
            layer.placeholders(&targets[..slots]);
            layer.attach(out, &path, &mut omitted);
        }
        #[cfg(feature = "pptx")]
        if timed && let Some(slide) = child.as_pptx() {
            let first = out.items.len();
            let complete = slide.dump_animations(&mut |id, paragraph, props| {
                let Some((_, i, paragraphs)) = targets.iter().find(|t| t.0 == id) else {
                    return false;
                };
                let mut parent = format!("{path}/shape[{i}]");
                if let Some(n) = paragraph {
                    if n as usize >= *paragraphs {
                        return false;
                    }
                    parent.push_str(&format!("/paragraph[{}]", u64::from(n) + 1));
                }
                out.add(&parent, ElementKind::Animation, props);
                true
            });
            if let Some(size) = sizes.last_mut() {
                size.effects = out.items.len() - first;
            }
            animations.extend(out.items.drain(first..));
            if !complete {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        format!("dump omitted unsupported animation timing on {path}"),
                    )
                    .with_format(FileFormat::Pptx)
                    .with_property_wire("animation"),
                );
            }
        }
        if omitted.paint {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump omitted background, shape paint or effects on {} that cannot be replayed",
                        child.positional_path()
                    ),
                )
                .with_format(FileFormat::Pptx),
            );
        }
        if let Some((first, count)) = omitted.paragraphs.take() {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump cannot preserve individual paragraph formatting on {} ({count} affected), first at {first}",
                        child.positional_path()
                    ),
                )
                .with_format(FileFormat::Pptx),
            );
        }
    }
    #[cfg(feature = "pptx")]
    let link_count = omitted.resolve_links(&slide_numbers, &mut sizes, _extras);
    #[cfg(feature = "pptx")]
    for loss in &omitted.losses {
        loss.warn(out);
    }
    if let Some((first, count)) = omitted.long_text {
        let plural = if count == 1 { "" } else { "s" };
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("dump omitted oversized text in {count} drawing{plural}, first at {first}"),
            )
            .with_property_wire("text"),
        );
    }
    for (kind, path, count) in skipped {
        let mut message = format!("dump skipped the {kind} at {path}");
        if count > 1 {
            message.push_str(&format!(" and {} more", count - 1));
        }
        out.warnings
            .push(Error::new(Code::UnsupportedElement, message));
    }
    #[cfg(feature = "pptx")]
    let more_drawings = have_drawings || link_count != 0 || omitted.rich;
    #[cfg(feature = "pptx")]
    let (keep, fits) = if !tables.is_empty() || more_drawings || matched_type {
        history::plan(out, &sizes, animations.len() + link_count)
    } else if !animations.is_empty() {
        (Vec::new(), history::fits(out, &sizes))
    } else {
        (Vec::new(), true)
    };
    #[cfg(feature = "pptx")]
    if _selected.is_empty()
        && let Some(selected) = tables.select(out, &mut sizes, keep, !more_drawings)
    {
        // Groups and connector targets can refer to later table ordinals.
        out.items.truncate(start.0);
        out.warnings.truncate(start.1);
        return slides_by_layout(out, root, format, by_type, _extras, &selected);
    }
    #[cfg(feature = "pptx")]
    if more_drawings
        && (out.items.len() + link_count + animations.len()
            > crate::transaction::SemanticLimits::default().max_operations()
            || !fits)
    {
        // The omitted drawings may have changed both z-order and the
        // ordinals of later targets. Rebuild from the same source paths.
        out.items.truncate(start.0);
        out.warnings.truncate(start.1);
        return slides_by_layout(out, root, format, by_type, false, &[]);
    }
    #[cfg(feature = "pptx")]
    tables.warn(out);
    // Additional slides also grow the presentation relationships on each
    // subsequent edit. Keep the name matches if the larger deck cannot fit.
    #[cfg(feature = "pptx")]
    if matched_type
        && (out.items.len() > crate::transaction::SemanticLimits::default().max_operations()
            || !fits)
    {
        out.items.truncate(start.0);
        out.warnings.truncate(start.1);
        return slides_by_layout(out, root, format, false, _extras, &[]);
    }
    #[cfg(feature = "pptx")]
    for slide in sizes {
        out.items
            .extend(slide.links.into_iter().map(|(item, _)| item));
    }
    // Prioritize the shapes, including those on later slides. Dropping
    // only the last effects could also break a chain of relative triggers.
    #[cfg(feature = "pptx")]
    if !animations.is_empty() {
        let limit = if out.items.len() + animations.len()
            > crate::transaction::SemanticLimits::default().max_operations()
        {
            "operation"
        } else if !fits {
            "history"
        } else {
            out.items.extend(animations);
            return Ok(());
        };
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("dump omitted animations to fit the batch {limit} limit"),
            )
            .with_format(FileFormat::Pptx)
            .with_property_wire("animation"),
        );
    }
    Ok(())
}

fn add_shape(
    out: &mut Out,
    omitted: &mut Omissions,
    shape: &Node<'_>,
    path: &str,
    count: usize,
    order: Option<i64>,
    _final_path: (&str, usize),
) -> Result<usize> {
    let mut props = shape_props(
        out,
        omitted,
        shape,
        ElementKind::Shape,
        Command::Add,
        // The outline names its color and width.
        &["text", "textOutline.color", "textOutline.width"],
    )?;
    let text = shape_text(shape, &mut omitted.long_text)?;
    #[cfg(feature = "pptx")]
    let (start, mut text) = (out.items.len(), text);
    #[cfg(feature = "pptx")]
    runs::shape(
        out,
        omitted,
        shape,
        &mut props,
        &mut text,
        (path, count),
        format_args!("{}/shape[{}]", _final_path.0, _final_path.1),
    );
    #[cfg(feature = "pptx")]
    let edits = out.items.len() - start;
    if let Some(order) = order {
        props.push(crate::Key::wire("zorder"), order);
    }
    let mut paragraphs = usize::from(!text.is_empty());
    #[cfg(feature = "pptx")]
    if props
        .get(crate::Key::wire("geometry"))
        .and_then(|v| v.as_text())
        .is_some_and(|name| name.parse::<litchi_drawingml::geom::Preset>().is_err())
    {
        // The shape writer accepts only a preset and its adjustments.
        props.retain(&mut |k, _| !matches!(k, "geometry" | "adjustments"));
        omitted.note(shape, "unsupported shape geometry");
    }
    // The blanket font assignment also targets the other scripts. A
    // template may give each one a different font.
    #[cfg(feature = "pptx")]
    if props.get(crate::Key::wire("font.latin")).is_some()
        && (props.get(crate::Key::wire("font.ea")).is_some()
            || props.get(crate::Key::wire("font.cs")).is_some())
    {
        props.retain(&mut |key, _| key != "font");
    }
    // Keep adjacent additions in a single splice. Only multiline
    // bodies need the paragraph replacement writer.
    let multiline = text.contains(['\n', '\u{b}']);
    if multiline {
        paragraphs = text.split_terminator('\n').count();
        out.add(path, ElementKind::Shape, props);
        out.set(
            &format!("{path}/shape[{count}]"),
            Props::new().with(crate::Key::wire("text"), text),
        );
    } else {
        if !text.is_empty() {
            props.push(crate::Key::wire("text"), text);
        }
        out.add(path, ElementKind::Shape, props);
    }
    #[cfg(feature = "pptx")]
    out.items[start..].rotate_left(edits);
    Ok(paragraphs)
}

fn skip(skipped: &mut Vec<(ElementKind, String, usize)>, node: &Node<'_>) {
    let kind = node.kind();
    if let Some((_, _, count)) = skipped.iter_mut().find(|e| e.0 == kind) {
        *count += 1;
    } else {
        skipped.push((kind, node.positional_path().to_string(), 1));
    }
}

/// The OPC publication audit bounds each XML token independently.
const XML_TOKEN_BYTES: usize = 4 * 1024 * 1024;

fn shape_text(shape: &Node<'_>, long_text: &mut Option<(String, usize)>) -> Result<String> {
    let flat = text(shape)?;
    // Joining individually valid runs can exceed the OPC publication
    // limit for one XML token. Breaks and entity references split tokens.
    if flat.len() > XML_TOKEN_BYTES
        && flat
            .split(['\n', '\r', '\u{b}', '&', '<', '>', '"', '\''])
            .any(|s| s.len() > XML_TOKEN_BYTES)
    {
        let (_, count) = long_text.get_or_insert_with(|| (shape.positional_path().to_string(), 0));
        *count += 1;
        return Ok(String::new());
    }
    #[cfg(feature = "pptx")]
    if flat.contains('\n')
        && let Some(node) = shape.as_pptx()
    {
        return Ok(node.replay_text(flat));
    }
    Ok(flat)
}

/// A placeholder's `phType`, `None` for other shapes.
fn placeholder_type(node: &Node<'_>) -> Result<Option<String>> {
    Ok(node
        .view()
        .format()?
        .find(|prop| prop.key() == "phType")
        .map(|prop| prop.to_string()))
}

// Each kind of omission is reported at most once per slide.
fn shape_props(
    out: &mut Out,
    _omitted: &mut Omissions,
    node: &Node<'_>,
    kind: ElementKind,
    command: Command,
    exclude: &[&str],
) -> Result<Props<'static>> {
    let format = node.view().format()?;
    #[cfg(feature = "pptx")]
    let format = format.for_pptx_dump(kind, &mut _omitted.paint);
    let props = out.props_from(node, kind, command, exclude, Some(format))?;
    #[cfg(feature = "pptx")]
    if !_omitted.paint
        && let Some(paragraphs) = node
            .as_pptx()
            .and_then(|shape| shape.cached_shape_paragraphs())
    {
        // A gradient or outline of the glyphs with more than its keys say.
        _omitted.paint = paragraphs
            .iter()
            .flat_map(|paragraph| &paragraph.runs)
            .filter_map(|run| run.properties.paint.as_ref())
            .any(|paint| paint.partial);
    }
    #[cfg(feature = "pptx")]
    if let Some(paragraphs) = node
        .as_pptx()
        .and_then(|shape| shape.cached_shape_paragraphs())
        && loses_paragraph_formatting(paragraphs, &props)
    {
        _omitted
            .paragraphs
            .get_or_insert_with(|| (node.positional_path().to_string(), 0))
            .1 += 1;
    }
    Ok(props)
}

// Shape properties apply to the whole body. Placeholder text replacements
// carry fewer of those properties.
#[cfg(feature = "pptx")]
fn loses_paragraph_formatting(
    paragraphs: &[litchi_drawingml::text::body::Paragraph],
    emitted: &Props<'_>,
) -> bool {
    use litchi_drawingml::text::body::{Bullet, ParagraphProperties};
    let Some((first, rest)) = paragraphs.split_first() else {
        return false;
    };
    let first = &first.properties;
    let local = |p: &ParagraphProperties| {
        p.level.is_some()
            || p.tab_stops.is_some()
            || p.default_run.as_ref().is_some_and(|r| r.language.is_some())
    };
    let missing = |name| emitted.get(crate::Key::wire(name)).is_none();
    local(first)
        || (first.bullet.is_some() && missing("list"))
        // A shape can carry the numbering scheme, but not a custom start.
        || matches!(first.bullet, Some(Bullet::AutoNumber { start_at: Some(2..), .. }))
        || (first.margin_left.is_some() && missing("marginLeft"))
        || (first.margin_right.is_some() && missing("marginRight"))
        || (first.indent.is_some() && missing("indent"))
        || (first.line_spacing.is_some() && missing("lineSpacing"))
        || (first.alignment.is_some() && missing("align"))
        || (first.space_before.is_some() && missing("spaceBefore"))
        || (first.space_after.is_some() && missing("spaceAfter"))
        || (first.right_to_left.is_some() && missing("direction"))
        || rest.iter().any(|paragraph| {
            let p = &paragraph.properties;
            local(p)
                || p.bullet != first.bullet
                || p.margin_left != first.margin_left
                || p.margin_right != first.margin_right
                || p.indent != first.indent
                || p.line_spacing != first.line_spacing
                || p.alignment != first.alignment
                || p.space_before != first.space_before
                || p.space_after != first.space_after
                || p.right_to_left != first.right_to_left
        })
}

#[cfg(all(test, feature = "pptx"))]
mod tests;
