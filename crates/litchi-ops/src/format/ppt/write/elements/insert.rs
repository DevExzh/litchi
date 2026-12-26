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
    let mut fonts = NewFonts::default();
    let values = admit_run(Operation::Add, file, node.props(), limits, &mut fonts)?;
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
                    "a run goes beside a run of the same paragraph",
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
                    let (offset, _) = body
                        .text()
                        .encode_utf16()
                        .enumerate()
                        .take(end)
                        .skip(range.start)
                        .filter(|(_, unit)| *unit == 11)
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
    let pos = runs.partition_point(|piece| piece.end <= at);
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
    let path = format!("{}/run[{}]", crate::node::Project::path(parent), pos + 1);
    let path = Path::parse(&path)
        .map(Path::into_owned)
        .map_err(|_| unsupported())?;
    Ok((finish_commit(file, native, limits)?, path))
}
