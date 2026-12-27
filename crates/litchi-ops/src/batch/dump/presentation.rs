//! Replay presentations slide by slide, restoring placeholders and shapes.
use super::{
    Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result, children, text,
};

#[cfg(feature = "pptx")]
mod history;

#[derive(Default)]
struct Omissions {
    paint: bool,
    paragraphs: bool,
    oversized_text: bool,
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    // The replay target's layouts and the placeholders each instantiates.
    let blank = crate::create(format)?;
    let mut layouts: Vec<(String, Vec<String>)> = Vec::new();
    let mut slides = 0_usize;
    #[cfg(feature = "pptx")]
    let mut equations = false;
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
        let layout = child
            .view()
            .format()?
            .find(|prop| prop.key() == "layout")
            .map(|prop| prop.to_string())
            .unwrap_or_default();
        let placeholders = match layouts.iter().find(|(name, _)| *name == layout) {
            Some((_, placeholders)) => Some(placeholders.clone()),
            None => {
                let probe = blank.add(
                    "/",
                    crate::NewNode::wire("slide").with_props(
                        Props::new().with(crate::Key::wire("layout"), layout.as_str()),
                    )?,
                );
                match probe {
                    Ok(added) => {
                        let slide = added.file.get(&added.path)?;
                        let mut types = Vec::new();
                        for shape in children(&slide) {
                            let shape = shape?;
                            if matches!(shape.kind(), ElementKind::Title | ElementKind::Placeholder)
                            {
                                types.push(placeholder_type(&shape)?.unwrap_or_default());
                            }
                        }
                        layouts.push((layout.clone(), types.clone()));
                        Some(types)
                    },
                    Err(_) => None,
                }
            },
        };
        let Some(mut placeholders) = placeholders.map(|types| {
            types
                .into_iter()
                .map(|kind| (kind, false))
                .collect::<Vec<(String, bool)>>()
        }) else {
            out.skip(&child);
            slides -= 1;
            continue;
        };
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
        let mut omitted = Omissions::default();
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
        props.push(crate::Key::wire("layout"), layout);
        #[cfg(feature = "pptx")]
        if let Some(slide) = child.as_pptx() {
            if slide.has_equation_markup() {
                equations = true;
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
        if slide_props.get(crate::Key::wire("name")).is_none() {
            // `add` names a new slide; an unnamed source slide gets the
            // empty name, which reads back the same way on every replay.
            slide_props.push(crate::Key::wire("name"), "");
        }
        out.set(&path, slide_props);
        let mut added = Vec::new();
        #[cfg(feature = "pptx")]
        let mut targets = child
            .as_pptx()
            .filter(|s| s.has_timing())
            .map(|_| Vec::new());
        for shape in children(&child) {
            let shape = shape?;
            match shape.kind() {
                ElementKind::Title | ElementKind::Placeholder => {
                    let kind = placeholder_type(&shape)?.unwrap_or_default();
                    let slot = placeholders
                        .iter()
                        .position(|(existing, used)| !*used && *existing == kind);
                    let Some(slot) = slot else {
                        out.skip(&shape);
                        continue;
                    };
                    placeholders[slot].1 = true;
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
                    let text = shape_text(&shape, &mut omitted)?;
                    #[cfg(feature = "pptx")]
                    if let Some(targets) = &mut targets
                        && let Some(id) = shape.as_pptx().and_then(|s| s.shape()?.view().id())
                    {
                        targets.push((id, slot, text.split_terminator('\n').count()));
                    }
                    if !text.is_empty() {
                        props.push(crate::Key::wire("text"), text);
                    }
                    out.set(&format!("{path}/shape[{}]", slot + 1), props);
                },
                ElementKind::Shape => added.push(shape),
                _ => out.skip(&shape),
            }
        }
        // The created slide's placeholders the source slide lacks.
        for (slot, (_, used)) in placeholders.iter().enumerate().rev() {
            if !used {
                out.remove(&format!("{path}/shape[{}]", slot + 1));
            }
        }
        let mut count = placeholders.iter().filter(|(_, used)| *used).count();
        #[cfg(feature = "pptx")]
        if let Some(targets) = &mut targets {
            for (_, slot, _) in targets.iter_mut() {
                *slot = placeholders[..=*slot]
                    .iter()
                    .filter(|(_, used)| *used)
                    .count();
            }
        }
        for shape in added {
            let props = shape_props(
                out,
                &mut omitted,
                &shape,
                ElementKind::Shape,
                Command::Add,
                // The outline names its color and width.
                &["text", "textOutline.color", "textOutline.width"],
            )?;
            out.add(&path, ElementKind::Shape, props);
            count += 1;
            let text = shape_text(&shape, &mut omitted)?;
            #[cfg(feature = "pptx")]
            if let Some(targets) = &mut targets
                && let Some(id) = shape.as_pptx().and_then(|s| s.shape()?.view().id())
            {
                targets.push((id, count, text.split_terminator('\n').count()));
            }
            // Text goes through `set`, whose `\n` separates paragraphs.
            if !text.is_empty() {
                out.set(
                    &format!("{path}/shape[{count}]"),
                    Props::new().with(crate::Key::wire("text"), text),
                );
            }
        }
        #[cfg(feature = "pptx")]
        if let Some(targets) = targets
            && let Some(slide) = child.as_pptx()
        {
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
        if omitted.oversized_text {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!("dump omitted text on {path} exceeding the slide string limit"),
                )
                .with_format(format)
                .with_property_wire("text"),
            );
        }
        if omitted.paragraphs {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump cannot preserve individual paragraph formatting on {}",
                        child.positional_path()
                    ),
                )
                .with_format(FileFormat::Pptx),
            );
        }
    }
    // Prioritize the shapes, including those on later slides. Dropping
    // only the last effects could also break a chain of relative triggers.
    #[cfg(feature = "pptx")]
    if !animations.is_empty() {
        let limit = if out.items.len() + animations.len()
            > crate::transaction::SemanticLimits::default().max_operations()
        {
            "operation"
        } else if !history::fits(out, &sizes) {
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
    // Alternating adds and sets retain two slide snapshots per edit.
    // Single-line fallbacks can share their shape add, so consecutive
    // text boxes go through a single native edit.
    #[cfg(feature = "pptx")]
    if equations
        && (out.items.len() > crate::transaction::SemanticLimits::default().max_operations()
            || !history::fits(out, &sizes))
    {
        out.items.dedup_by(|set, add| {
            if add.kind.as_deref() == Some("shape")
                && set.command == "set"
                && let Some(props) = &set.props
                && props.len() == 1
                && let Some(text) = props
                    .get(crate::Key::wire("text"))
                    .and_then(|v| v.as_text())
                && !text.contains(['\n', '\r', '\u{b}'])
            {
                add.props
                    .get_or_insert_default()
                    .extend(set.props.take().unwrap_or_default());
                return true;
            }
            false
        });
    }
    Ok(())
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
    #[cfg(feature = "pptx")]
    if !_omitted.paragraphs
        && let Some(paragraphs) = node
            .as_pptx()
            .and_then(|shape| shape.cached_shape_paragraphs())
    {
        _omitted.paragraphs = loses_paragraph_formatting(paragraphs, &props);
    }
    Ok(props)
}

// Replay broadcasts the first paragraph's shape properties to the whole
// body. A placeholder text replacement carries fewer of those properties.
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
