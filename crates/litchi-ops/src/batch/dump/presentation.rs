//! Replay presentations slide by slide, restoring placeholders, shapes and notes.
use super::{
    Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result, children, text,
};

pub(super) fn presentation(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    // The replay target's layouts and the placeholders each instantiates.
    let blank = crate::create(format)?;
    let mut layouts: Vec<(String, Vec<String>)> = Vec::new();
    let mut slides = 0_usize;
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
        let mut props = out.props(
            &child,
            ElementKind::Slide,
            Command::Add,
            &["layout", "name", "hidden"],
        )?;
        props.push(crate::Key::wire("layout"), layout);
        out.add("/", ElementKind::Slide, props);
        let path = format!("/slide[{slides}]");
        let mut slide_props = out.props(
            &child,
            ElementKind::Slide,
            Command::Set,
            &["layout", "notes", "transition"],
        )?;
        if slide_props.get(crate::Key::wire("name")).is_none() {
            // `add` names a new slide; an unnamed source slide gets the
            // empty name, which reads back the same way on every replay.
            slide_props.push(crate::Key::wire("name"), "");
        }
        out.set(&path, slide_props);
        let mut omitted_paint = false;
        #[cfg(feature = "pptx")]
        let mut warned = false;
        let mut added = Vec::new();
        for shape in children(&child) {
            let shape = shape?;
            #[cfg(feature = "pptx")]
            if !warned
                && format == FileFormat::Pptx
                && super::pptx::has_paragraph_formatting(&shape)
            {
                warned = true;
                out.warnings.push(Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump cannot preserve individual paragraph formatting on {}",
                        child.positional_path()
                    ),
                ));
            }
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
                        &mut omitted_paint,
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
                    let text = text(&shape)?;
                    if !text.is_empty() {
                        props.push(crate::Key::wire("text"), text);
                    }
                    out.set(&format!("{path}/shape[{}]", slot + 1), props);
                },
                ElementKind::Shape => added.push(shape),
                ElementKind::Notes => {
                    let text = text(&shape)?;
                    if !text.is_empty() {
                        out.set(
                            &format!("{path}/notes"),
                            Props::new().with(crate::Key::wire("text"), text),
                        );
                    }
                },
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
        for shape in added {
            let props = shape_props(
                out,
                &mut omitted_paint,
                &shape,
                ElementKind::Shape,
                Command::Add,
                &["text"],
            )?;
            out.add(&path, ElementKind::Shape, props);
            count += 1;
            // Text goes through `set`, whose `\n` separates paragraphs.
            let text = text(&shape)?;
            if !text.is_empty() {
                out.set(
                    &format!("{path}/shape[{count}]"),
                    Props::new().with(crate::Key::wire("text"), text),
                );
            }
        }
        if omitted_paint {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump omitted shape paint or effects on {path} that cannot be replayed"
                    ),
                )
                .with_format(FileFormat::Pptx),
            );
        }
    }
    Ok(())
}

/// A placeholder's `phType`, `None` for other shapes.
fn placeholder_type(node: &Node<'_>) -> Result<Option<String>> {
    Ok(node
        .view()
        .format()?
        .find(|prop| prop.key() == "phType")
        .map(|prop| prop.to_string()))
}

// A slide reports omitted paint once, even if several of its shapes
// have colors or effects the batch vocabulary cannot express.
fn shape_props(
    out: &mut Out,
    _omitted: &mut bool,
    node: &Node<'_>,
    kind: ElementKind,
    command: Command,
    exclude: &[&str],
) -> Result<Props<'static>> {
    let format = node.view().format()?;
    #[cfg(feature = "pptx")]
    let format = format.for_pptx_dump(kind, _omitted);
    out.props_from(node, kind, command, exclude, Some(format))
}
