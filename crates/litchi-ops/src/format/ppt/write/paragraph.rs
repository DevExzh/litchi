//! Insert paragraphs at a native paragraph boundary, then format their exact span.
use super::{
    Code, Error, FileFormat, Kind, LimitKind, Node, PARAGRAPH_WRITE_TABLE, Placement, Position,
    Ppt, Props, Result, SemanticLimits, WriteCommit, admit_text_prop, authored_charge, bound,
    elements, finish_commit, fonts::NewFonts, presentation, ruler, stage_structural,
    unsupported_target,
};
use crate::format::ppt::{Nav, spec};
use crate::path::Path;

pub(super) fn text(props: &Props<'_>, limits: &SemanticLimits) -> Result<String> {
    let mut text = admit_text_prop(props, &PARAGRAPH_WRITE_TABLE, limits)?;
    if text.contains('\n') {
        text = text.replace("\r\n", "\r").replace('\n', "\r");
    }
    Ok(text)
}

pub(super) fn add(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    if !matches!(parent.property_kind(), Kind::Shape | Kind::Placeholder) {
        return Err(
            Error::new(Code::UnsupportedType, "a paragraph needs a text body")
                .with_format(FileFormat::Ppt),
        );
    }
    let unsupported = || unsupported_target("select a direct slide shape with one text body");
    let target = parent.native_shape_target().ok_or_else(unsupported)?;
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let props = node.props();
    authored_charge(props, 1, limits)?;
    // Validate the whole request before the individual style and ruler
    // parsers can combine equivalent values.
    let mut seen = [false; spec::PARAGRAPH_CAPABILITY_PROPS.len()];
    for (key, _) in props.iter() {
        let Some(i) = spec::PARAGRAPH_CAPABILITY_PROPS
            .iter()
            .position(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
        else {
            return Err(super::text::property_error(
                key.as_str(),
                Error::new(
                    Code::UnsupportedProperty,
                    "this property cannot be set on a new PPT paragraph",
                ),
            ));
        };
        if seen[i] {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate paragraph property")
                    .with_property_wire(key.as_str()),
            );
        }
        seen[i] = true;
    }
    let mut fonts = NewFonts::default();
    let (rest, ruler) =
        ruler::parse(&[], props).map_err(|e| super::text::authored_key(e, props))?;
    let style_key = rest
        .iter()
        .map(|(key, _)| key.as_str())
        .find(|key| !key.eq_ignore_ascii_case("text") && !key.eq_ignore_ascii_case("lang"));
    let (rest, style, language) =
        elements::body_values(file, &[], super::Operation::Add, &rest, limits, &mut fonts)
            .map_err(|e| super::text::authored_key(e, props))?;
    let text = text(&rest, limits)?;
    let body = parent.paragraph_source()?;
    let original = body.replacement_source().ok_or_else(unsupported)?;
    let count = if original.is_empty() {
        0
    } else {
        original.split('\r').count()
    };
    let index = match node.placement() {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get().min(count),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let sibling = crate::path::resolve::get(&Nav::new(file), path)?;
            let index = sibling
                .paragraph_index()
                .filter(|_| sibling.native_shape_target() == Some(target))
                .ok_or_else(|| {
                    Error::new(
                        Code::InvalidArgument,
                        "a paragraph goes beside a paragraph of the same body",
                    )
                })?;
            (index + usize::from(matches!(node.placement(), Some(Placement::After(_))))).min(count)
        },
        _ => {
            return Err(unsupported_target(
                "a paragraph is placed at the start, the end, a position or beside a sibling",
            ));
        },
    };
    let pos = Position::new(index);
    let inserted = index..index + text.split('\r').count();
    let mut key = "text";
    let indent = ruler.margin.is_some() || ruler.indent.is_some();
    let operations = 1
        + fonts.len()
        + usize::from(style != Default::default())
        + usize::from(language.is_some())
        + usize::from(indent)
        + usize::from(ruler.tabs.is_some());
    let native = stage_structural(file, operations, limits, |edit| {
        fonts.stage(edit)?;
        let span = edit.insert_paragraphs(target, pos, &text)?;
        if style != Default::default() {
            key = if style.paragraph.bullet.is_some() {
                "list"
            } else {
                style_key.unwrap_or("text")
            };
            edit.set_text_style(target, None, span.clone(), &style)?;
        }
        if let Some(language) = language {
            key = "lang";
            edit.set_text_language(target, span, language)?;
        }
        if indent {
            key = if ruler.indent.is_some() {
                "indent"
            } else {
                "marginLeft"
            };
            edit.set_paragraph_ruler(target, inserted.clone(), ruler.margin, ruler.indent, None)?;
        }
        if let Some((_, stops)) = ruler.tabs {
            key = "tabs";
            edit.set_paragraph_ruler(target, inserted, None, None, Some(&stops))?;
        }
        Ok(())
    })
    .map_err(|e| super::text::authored_key(presentation::named_error(e, key), props))?;
    let path = format!(
        "{}/paragraph[{}]",
        crate::node::Project::path(parent),
        index + 1
    );
    let path = Path::parse(&path)
        .map(Path::into_owned)
        .map_err(|_| unsupported())?;
    Ok((finish_commit(file, native, limits)?, path))
}
