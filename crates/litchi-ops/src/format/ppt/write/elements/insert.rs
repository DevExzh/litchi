//! An inserted run has its own UTF-16 span even when it matches its neighbour.
use super::{
    Code, Element, Error, FileFormat, LimitKind, NewFonts, Node, Operation, Placement, Ppt, Result,
    SemanticLimits, WriteCommit, admit_run, bound, finish_commit, invalid, stage_structural,
    unsupported_target,
};
use crate::format::ppt::{
    Nav,
    elements::{pieces, shape_runs},
};
use crate::path::Path;

pub(in crate::format::ppt::write) fn add_run(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    let Some(index) = parent.paragraph_index() else {
        return Err(
            Error::new(Code::UnsupportedType, "runs go into a paragraph")
                .with_format(FileFormat::Ppt),
        );
    };
    let unsupported = || unsupported_target("select a paragraph of a direct slide shape");
    let target = parent.native_shape_target().ok_or_else(unsupported)?;
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let line_break = node.kind_name().eq_ignore_ascii_case("linebreak")
        || node.kind_name().eq_ignore_ascii_case("br");
    if line_break && let Some((key, _)) = node.props().iter().next() {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "a PPT line break has no properties",
        )
        .with_format(FileFormat::Ppt)
        .with_property_wire(key.as_str()));
    }
    let mut fonts = NewFonts::default();
    let values = admit_run(
        Operation::Add,
        false,
        file,
        node.props(),
        limits,
        &mut fonts,
    )?;
    let text = if line_break {
        "\u{b}"
    } else {
        let text = values
            .text
            .as_deref()
            .filter(|t| !t.is_empty())
            .ok_or_else(|| {
                Error::new(Code::MissingProperty, "a PPT run needs text")
                    .with_format(FileFormat::Ppt)
                    .with_property_wire("text")
            })?;
        if text.contains(['\n', '\r', '\u{b}']) {
            return Err(invalid("run text cannot contain a line break").with_property_wire("text"));
        }
        text
    };
    let body = shape_runs(parent)?.ok_or_else(unsupported)?;
    let range = body.paragraph_range(Some(index)).ok_or_else(unsupported)?;
    let runs = pieces(&body, index);
    let end = range.end - 1;
    let at = match node.placement() {
        None | Some(Placement::End) => end,
        Some(Placement::Start) => range.start,
        Some(Placement::Position(pos)) => runs.get(pos.get()).map_or(end, |r| r.start),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let sibling = crate::path::resolve::get(&Nav::new(file), path)?;
            let invalid_position = || {
                Error::new(
                    Code::InvalidArgument,
                    "select a run or line break in the same paragraph",
                )
                .with_format(FileFormat::Ppt)
            };
            if sibling.native_shape_target() != Some(target) {
                return Err(invalid_position());
            }
            let after = matches!(node.placement(), Some(Placement::After(_)));
            match sibling.element_item() {
                Some(Element::Run {
                    paragraph, piece, ..
                }) if *paragraph == index => {
                    if after {
                        piece.end
                    } else {
                        piece.start
                    }
                },
                Some(Element::LineBreak {
                    paragraph,
                    index: ordinal,
                    ..
                }) if *paragraph == index => {
                    let offset = breaks(body.text(), range.start..end)
                        .nth(*ordinal)
                        .ok_or_else(invalid_position)?;
                    offset + usize::from(after)
                },
                _ => return Err(invalid_position()),
            }
        },
        _ => {
            return Err(unsupported_target(
                "a run is placed at the start, the end, a position or beside a sibling",
            ));
        },
    };
    let (kind, pos) = if line_break {
        ("linebreak", breaks(body.text(), range.start..at).count())
    } else {
        ("run", runs.partition_point(|piece| piece.end <= at))
    };
    let baseline = body
        .runs()
        .iter()
        .find(|r| at < r.start + r.length)
        .and_then(|r| r.format.position())
        .unwrap_or_default();
    let native = stage_structural(
        file,
        fonts.len() + 1 + usize::from(values.language.is_some()),
        limits,
        |edit| {
            fonts.stage(edit)?;
            edit.replace_run(target, at..at, text, &values.style_at(baseline))?;
            if let Some(language) = values.language {
                edit.set_text_language(target, at..at + text.encode_utf16().count(), language)?;
            }
            Ok(())
        },
    )?;
    let path = format!("{}/{kind}[{}]", crate::node::Project::path(parent), pos + 1);
    let path = Path::parse(&path)
        .map(Path::into_owned)
        .map_err(|_| unsupported())?;
    Ok((finish_commit(file, native, limits)?, path))
}

/// Resolve every UTF-16 span before deleting anything. Work backwards
/// within each text body to keep earlier offsets valid.
pub(in crate::format::ppt::write) fn remove_text(
    file: &Ppt,
    nodes: &[Node<'_>],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let unsupported = || unsupported_target("select a run or line break in a direct slide shape");
    let mut spans = Vec::with_capacity(nodes.len());
    for node in nodes {
        let target = node.native_shape_target().ok_or_else(unsupported)?;
        let span = match node.element_item() {
            Some(Element::Run { piece, .. }) => piece.start..piece.end,
            Some(Element::LineBreak {
                paragraph, index, ..
            }) => {
                let body = shape_runs(node)?.ok_or_else(unsupported)?;
                let range = body
                    .paragraph_range(Some(*paragraph))
                    .ok_or_else(unsupported)?;
                let offset = breaks(body.text(), range.start..range.end - 1)
                    .nth(*index)
                    .ok_or_else(unsupported)?;
                offset..offset + 1
            },
            _ => return Err(unsupported()),
        };
        spans.push((target, span));
    }
    spans.sort_unstable_by_key(|(target, range)| (target.slide(), target.shape(), range.start));
    spans.dedup();
    super::super::admit_structural_targets(spans.len(), limits)?;
    let native = stage_structural(file, spans.len(), limits, |edit| {
        for (target, range) in spans.into_iter().rev() {
            edit.replace_run(target, range, "", &Default::default())?;
        }
        Ok(())
    })?;
    finish_commit(file, native, limits)
}

fn breaks(text: &str, range: std::ops::Range<usize>) -> impl Iterator<Item = usize> {
    text.encode_utf16()
        .enumerate()
        .take(range.end)
        .skip(range.start)
        .filter_map(|(pos, unit)| (unit == 11).then_some(pos))
}
