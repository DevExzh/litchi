//! Replay presentations slide by slide, restoring placeholders and shapes.
use super::{
    Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result, children, text,
};

#[cfg(feature = "pptx")]
mod additions;
#[cfg(feature = "pptx")]
mod drawings;
#[cfg(feature = "pptx")]
mod history;
#[cfg(feature = "pptx")]
mod links;
#[cfg(feature = "pptx")]
mod paragraphs;
#[cfg(feature = "pptx")]
mod runs;
#[cfg(feature = "pptx")]
mod tables;
#[cfg(feature = "pptx")]
mod zoom;

#[cfg(feature = "pptx")]
pub(super) fn metadata_near(items: &[super::BatchItem<'static>], reserve: usize) -> bool {
    history::near(weight(items, reserve, 0))
}

/// How many of the charts at the end of `items` certainly fit. Each reserve
/// includes those of the charts before it. The slide images before and after a
/// chart are part of the ordinary slide bounds.
#[cfg(feature = "pptx")]
pub(super) fn charts_fit(items: &[super::BatchItem<'static>], reserves: &[usize]) -> usize {
    let start = items.len() - reserves.len();
    let fits = |n: usize| !history::over(weight(&items[..start + n], reserves[n - 1], n));
    if fits(reserves.len()) {
        return reserves.len();
    }
    let (mut low, mut high) = (0, reserves.len());
    while high > low + 1 {
        let middle = low.midpoint(high);
        if fits(middle) {
            low = middle;
        } else {
            high = middle;
        }
    }
    low
}

/// The larger history of both modes, or the maximum if a slide or the
/// number of package parts can be refused before the history is full.
#[cfg(feature = "pptx")]
fn weight(items: &[super::BatchItem<'static>], reserve: usize, charts: usize) -> usize {
    [crate::BatchMode::Atomic, crate::BatchMode::BestEffort]
        .into_iter()
        .map(|mode| {
            let mut bytes = reserve;
            // The slide bounds include media, model and preview parts.
            // Allow one relationship part per slide and up to six parts
            // per chart including its workbook, style and colour resources.
            let mut parts = 64 + 6 * charts;
            for slide in history::bounds_for(items, mode, true) {
                parts += 1 + slide.parts;
                if slide.crowded
                    || (charts != 0 && parts > litchi_pptx::opened::Limits::DEFAULT.max_parts())
                {
                    return usize::MAX;
                }
                bytes = bytes
                    .saturating_add(slide.history)
                    .saturating_add(slide.parts.saturating_mul(512));
            }
            bytes
        })
        .fold(0, usize::max)
}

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
    oversized_text: bool,
}

/// What a dump writes of the parts that not every replay has room for.
#[derive(Default)]
struct Choice {
    /// Whether each slide has all that can be replayed. The others have only
    /// their text boxes and placeholders, and tables without formatting.
    full: Vec<bool>,
    /// The tables to leave out, by their source paths.
    #[cfg(feature = "pptx")]
    dropped: std::collections::HashSet<String>,
    /// Whether to keep the animations. By default the measure decides.
    #[cfg(feature = "pptx")]
    animated: Option<bool>,
}

/// What `slides` leaves to settle.
#[cfg(feature = "pptx")]
struct Written {
    tables: tables::Tables,
    zooms: zoom::Zooms,
    /// The place of each source slide in the replay, from one, or zero.
    numbers: Vec<usize>,
    /// Anything that a dump without full slides lacks.
    more: bool,
    /// Bytes that the replay retains on each source slide for the deferred
    /// links that the runs of their boxes repeat.
    repeated: Vec<usize>,
    /// The limit that leaves the animations out.
    limit: Option<&'static str>,
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    #[cfg(feature = "pptx")]
    {
        additions::settle(out, root, format)?;
        if root
            .as_pptx()
            .is_some_and(|node| node.has_design_drawings())
        {
            warn(out,format,None,
                "dump omits text frames and drawings on slide masters and layouts because replay uses the destination templates".into());
        }
        Ok(())
    }
    #[cfg(not(feature = "pptx"))]
    slides(out, root, format, &Choice::default())
}

#[cfg(feature = "pptx")]
type Outcome = Written;
#[cfg(not(feature = "pptx"))]
type Outcome = ();

fn slides(out: &mut Out, root: &Node<'_>, format: FileFormat, choice: &Choice) -> Result<Outcome> {
    #[cfg(feature = "pptx")]
    {
        let start = (out.items.len(), out.warnings.len());
        let mut pictures = crate::format::pptx::Pictures::default();
        let first = project(out, root, format, choice, &mut pictures)?;
        if !pictures.displaced {
            return Ok(first);
        }
        // Only an SVG with no usable preview can change picture ordinals.
        // Project once more without those extras, so links still address
        // the right shapes. No batch is executed here.
        out.items.truncate(start.0);
        out.warnings.truncate(start.1);
        drop(first);
        pictures = Default::default();
        pictures.previews_only = true;
        project(out, root, format, choice, &mut pictures)
    }
    #[cfg(not(feature = "pptx"))]
    project(out, root, format, choice)
}

fn project(
    out: &mut Out,
    root: &Node<'_>,
    format: FileFormat,
    choice: &Choice,
    #[cfg(feature = "pptx")] pictures: &mut crate::format::pptx::Pictures,
) -> Result<Outcome> {
    #[cfg(feature = "pptx")]
    let mut matched_type = false;
    #[cfg(feature = "pptx")]
    {
        out.embedded = Default::default();
    }
    // The replay target's layouts and the placeholders each instantiates.
    let blank = crate::create(format)?;
    let mut layouts = Vec::new();
    let mut slides = 0_usize;
    let mut skipped = Vec::new();
    let mut omitted = Omissions::default();
    #[cfg(feature = "pptx")]
    let mut slide_numbers = Vec::new();
    #[cfg(feature = "pptx")]
    let mut have_drawings = false;
    #[cfg(feature = "pptx")]
    let mut tables = tables::Tables::default();
    #[cfg(feature = "pptx")]
    let mut zooms = zoom::Zooms::default();
    #[cfg(feature = "pptx")]
    let mut animations = Vec::new();
    #[cfg(feature = "pptx")]
    let mut sizes = Vec::new();
    let mut full = choice.full.iter();
    for child in children(root) {
        let child = child?;
        if child.kind() != ElementKind::Slide {
            // Masters, layouts and the theme come with the created deck.
            continue;
        }
        let full = full.next().copied().unwrap_or_default();
        #[cfg(feature = "pptx")]
        {
            omitted.extras = full;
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
        let index = match layouts.iter().position(|(name, ty, selected, _)| {
            *name == layout && *ty == kind && (full || *selected == layout)
        }) {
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
                        let Some(added) = (full && !kind.is_empty())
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
            warn(
                out,
                FileFormat::Pptx,
                Some("notes"),
                format!(
                    "dump omitted the speaker notes page on {}",
                    child.positional_path()
                ),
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
                warn(
                    out,
                    FileFormat::Pptx,
                    Some("transition"),
                    format!(
                        "dump cannot preserve the transition on {}",
                        child.positional_path()
                    ),
                );
            }
        }
        props.push(crate::Key::wire("layout"), layout.clone());
        #[cfg(feature = "pptx")]
        if let Some(slide) = child.as_pptx() {
            if slide.has_equation_markup() {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedElement,
                        format!("dump omitted equations on {}", child.positional_path()),
                    )
                    .with_format(FileFormat::Pptx),
                );
            }
            let (content, timing) = slide.replay_sizes().unwrap_or_default();
            sizes.push(history::Slide {
                first: out.items.len(),
                content,
                timing,
                effects: 0,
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
        zooms.slide(&child);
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
                            #[cfg(not(feature = "pptx"))]
                            "valign",
                            "textDirection",
                            "wrap",
                            "columns",
                            #[cfg(not(feature = "pptx"))]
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
                    #[cfg(feature = "pptx")]
                    drawings::placeholder_frame(out, &shape, &mut props);
                    // A placeholder inherits its transform from the layout;
                    // the PPTX writer sets geometry only on a complete local
                    // transform.
                    const GEOMETRY: [&str; 4] = ["x", "y", "width", "height"];
                    if props
                        .iter()
                        .any(|(key, _)| GEOMETRY.contains(&key.as_str()))
                    {
                        props.retain(&mut |key, _| !GEOMETRY.contains(&key));
                        out.warnings.push(Error::new(
                            Code::UnsupportedProperty,
                            format!(
                                "dump dropped the geometry of the {} at {}: a placeholder's geometry is not writable",
                                shape.kind(),
                                shape.positional_path()
                            ),
                        ).with_property_wire("x"));
                    }
                    let text = shape_text(&shape, &mut omitted)?;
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
                    if let Some(id) = shape_id(&shape) {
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
                ElementKind::Chart
                | ElementKind::Connector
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
        #[cfg(feature = "pptx")]
        let mut chart_count = 0;
        #[cfg(feature = "pptx")]
        let mut has_zoom = false;
        #[cfg(not(feature = "pptx"))]
        let added = added
            .into_iter()
            .enumerate()
            .map(|(i, (shape, _))| (shape, placeholders_kept + i + 1));
        for (shape, _before) in added {
            #[cfg(feature = "pptx")]
            // Resolve the native frame before either fallback writer sees it.
            if matches!(shape.kind(), ElementKind::Picture | ElementKind::Group)
                && zooms.capture(
                    &shape,
                    _before,
                    count - placeholders_kept + picture_count + table_count + layer.drawings(),
                )
            {
                has_zoom = true;
                continue;
            }
            #[cfg(feature = "pptx")]
            let Some(shape) = omitted.visible(shape)? else {
                continue;
            };
            #[cfg(feature = "pptx")]
            if shape.kind() == ElementKind::Chart {
                if let Some(mut chart) = shape
                    .as_pptx()
                    .and_then(crate::format::pptx::Node::dump_chart)
                {
                    // Chart commands follow all other drawings. Count only
                    // predecessors already admitted on this slide. Optional
                    // tables and zooms may still be dropped independently.
                    if table_count == 0 && !has_zoom {
                        let before = count - placeholders_kept
                            + _before
                            + picture_count
                            + layer.drawings()
                            + chart_count;
                        chart
                            .props
                            .push(crate::Key::wire("zorder"), (before + 1) as i64);
                    } else {
                        omitted.note(&shape, "drawing order");
                    }
                    out.embedded.record(&path, chart);
                    chart_count += 1;
                } else {
                    skip(&mut skipped, &shape);
                }
                continue;
            }
            #[cfg(feature = "pptx")]
            if shape.kind() != ElementKind::Table
                && shape.as_pptx().is_some()
                && !drawings::has_frame(&shape)
            {
                skip(&mut skipped, &shape);
                continue;
            }
            #[cfg(feature = "pptx")]
            if !full
                && matches!(
                    shape.kind(),
                    ElementKind::Picture | ElementKind::Group | ElementKind::Connector
                )
            {
                omitted.note(&shape, "replay limits");
                continue;
            }
            // Every retained drawing occupies one slot. The shape path counts
            // text boxes and placeholders only, independently of other frames.
            #[cfg(feature = "pptx")]
            let source = (_before < placeholders_kept).then_some(_before);
            #[cfg(feature = "pptx")]
            let _before = if !full && source.is_some() && shape.kind() != ElementKind::Table {
                // Reordering breaks up adjacent box additions. Keep the
                // boxes in one splice.
                omitted.note(&shape, "drawing order");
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
                let format = shape.view().format()?;
                let format = format.for_pptx_dump(ElementKind::Picture, &mut omitted.paint);
                let props = out.props_from(
                    &shape,
                    ElementKind::Picture,
                    Command::Add,
                    &["zorder", "cropLeft", "cropTop", "cropRight", "cropBottom"],
                    Some(format),
                );
                if let Ok(mut props) = props
                    && let Some(svg) = drawings::picture(&shape, &mut props, &mut omitted)
                    && picture
                        .and_then(|node| {
                            node.picture_source(
                                pictures,
                                out.items.len(),
                                &address,
                                svg.then(|| shape.positional_path().to_string()),
                            )
                        })
                        .is_some()
                {
                    omitted.frame(&shape, &mut props, "", format_args!("{address}"));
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
                // On the other slides, all boxes are above the placeholders.
                let order = if full {
                    order
                } else {
                    source.map(|before| (before + table_count + 1) as i64)
                };
                let place = (table_count + 1, source, order);
                if tables.push(out, &shape, &path, place, full, &choice.dropped) {
                    table_count += 1;
                    zooms.table();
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
                if timed && let Some(id) = shape_id(&shape) {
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
            zooms.drawings(
                count + picture_count + table_count + layer.drawings(),
                picture_count,
                if full { 0 } else { placeholders_kept },
            );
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
                warn(
                    out,
                    FileFormat::Pptx,
                    Some("animation"),
                    format!("dump omitted unsupported animation timing on {path}"),
                );
            }
        }
        if omitted.paint {
            warn(
                out,
                FileFormat::Pptx,
                None,
                format!(
                    "dump omitted background, shape paint or effects on {} that cannot be replayed",
                    child.positional_path()
                ),
            );
        }
        if std::mem::take(&mut omitted.oversized_text) {
            warn(
                out,
                format,
                Some("text"),
                format!("dump omitted text on {path} exceeding the slide string limit"),
            );
        }
        if let Some((first, count)) = omitted.paragraphs.take() {
            warn(
                out,
                FileFormat::Pptx,
                None,
                format!(
                    "dump cannot preserve individual paragraph formatting on {} ({count} affected), first at {first}",
                    child.positional_path()
                ),
            );
        }
    }
    #[cfg(feature = "pptx")]
    if let Some(presentation) = root.as_pptx() {
        pictures.finish(presentation, &mut |item, source, path, loss| {
            out.items[item]
                .props
                .get_or_insert_default()
                .push(crate::Key::wire("src"), source);
            if let Some(reason) = loss {
                omitted.record(ElementKind::Picture, reason, path);
            }
        });
    }
    #[cfg(feature = "pptx")]
    let (links, repeated) = omitted.resolve_links(&slide_numbers);
    #[cfg(feature = "pptx")]
    for loss in &omitted.losses {
        loss.warn(out);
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
    {
        tables.clear_cache();
        let more = have_drawings
            || !links.is_empty()
            || omitted.rich
            || matched_type
            || tables.formatted();
        // Prioritize the shapes, including those on later slides. Dropping
        // only the last effects could also break a chain of relative triggers.
        let limit = if animations.is_empty() {
            None
        } else if tables::others(&out.items).count() + links.len() + animations.len()
            > crate::transaction::SemanticLimits::default().max_operations()
        {
            Some("operation")
        } else if !choice
            .animated
            .unwrap_or_else(|| history::fits(out, &sizes))
        {
            Some("history")
        } else {
            None
        };
        // A click can lead to a later slide, and grouping moves its owner.
        out.items.extend(links);
        if limit.is_none() {
            out.items.extend(animations);
        }
        Ok(Written {
            tables,
            zooms,
            numbers: slide_numbers,
            more,
            repeated,
            limit,
        })
    }
    #[cfg(not(feature = "pptx"))]
    Ok(())
}

/// Name a loss that has the property `key`, or none of its own.
#[inline(never)] // Its callers would each hold a copy.
fn warn(out: &mut Out, format: FileFormat, key: Option<&'static str>, message: String) {
    let mut warning = Error::new(Code::UnsupportedProperty, message).with_format(format);
    if let Some(key) = key {
        warning = warning.with_property_wire(key);
    }
    out.warnings.push(warning);
}

#[cfg(feature = "pptx")]
#[inline(never)] // Its callers would each hold a copy.
fn frame<'a>(node: &'a Node<'_>) -> Option<litchi_pptx::shape::Shape<'a>> {
    Some(node.as_pptx()?.shape()?.view())
}

#[cfg(feature = "pptx")]
fn shape_id(node: &Node<'_>) -> Option<u32> {
    frame(node)?.id()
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
    let text = shape_text(shape, omitted)?;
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

fn shape_text(shape: &Node<'_>, _omitted: &mut Omissions) -> Result<String> {
    let flat = text(shape)?;
    // A slide string cannot be split into runs to evade the aggregate
    // limit. Keep the shape and warn once even for several such strings.
    #[cfg(feature = "pptx")]
    if flat.len() > 4 * 1024 * 1024 && shape.as_pptx().is_some() {
        _omitted.oversized_text = true;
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
    Ok(props)
}

#[cfg(all(test, feature = "pptx"))]
mod tests;
