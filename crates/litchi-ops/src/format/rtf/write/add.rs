//! Adding RTF elements and resolving insertion positions.

use super::super::Kind;
use super::{
    Code, Commit, Error, FileFormat, LimitKind, Nav, NewNode, Node, PARAGRAPH_TEXT_BYTES, Path,
    PathArg, Placement, Position, Predicate, Props, RUN_TEXT_BYTES, Resources, Result, Rtf,
    RunFormatPatch, RunTables, SemanticLimits, Step, appearance, bound, cell, lists, marks,
    name_eq, native_edit, numbering, objects, paragraph_fields, paragraph_position, publish_format,
    resolve_exact, run_format_patch, run_text, scripts, sections, staged_limit, story, styles,
    table,
};

/// Add one ordinary main-story paragraph through the native lifecycle editor.
///
/// The parent and placement are resolved against the unchanged source
/// snapshot.  The native edit owns the structural splice, source-closure
/// proof, and reversible history; this adapter only admits the unified node
/// shape and translates its final insertion position.
pub(crate) fn add_with_limits<'p, 'n>(
    file: &Rtf,
    parent: PathArg<'p>,
    node: NewNode<'n>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    add_command(file, parent, node, limits, false)
}

pub(crate) fn add_command(
    file: &Rtf,
    parent: PathArg<'_>,
    node: NewNode<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<(Commit, Path<'static>)> {
    file.admit_edit()?;
    if (name_eq(node.kind_name(), "num") || name_eq(node.kind_name(), "abstractNum"))
        && styles::collection(&parent, "numbering")
    {
        return numbering::add(file, &node, limits);
    }
    if name_eq(node.kind_name(), "style") && styles::collection(&parent, "styles") {
        return styles::add(file, &node, limits);
    }
    if sections::accepts(&parent, &node) {
        let mut sections = sections::Sections::default();
        let path = sections.push(file, &node, limits)?;
        return Ok((sections.commit(file, limits, 0)?, path));
    }
    if cell::applies(&parent, true)
        && ["paragraph", "p", "run", "r"]
            .iter()
            .any(|name| name_eq(node.kind_name(), name))
    {
        let (commit, path) = cell::edit(file, &parent, cell::Change::Add(&node, replay), limits)?;
        return Ok((
            commit,
            path.ok_or_else(|| Error::new(Code::InternalError, "missing RTF cell insertion path"))?,
        ));
    }
    if story::adds(&parent, &node) {
        let mut stories = story::Stories::new(file)?;
        let path = stories.add(&parent, &node, limits, replay, 0)?;
        return Ok((stories.commit(limits, false)?, path));
    }
    let parent = resolve_exact(file, &parent)?;
    if let Some(kind) = table::structure::kind(&node) {
        return table::structure::add(file, &parent, kind, &node, limits)
            .map_err(|e| e.with_format(FileFormat::Rtf));
    }
    if name_eq(node.kind_name(), "r") || name_eq(node.kind_name(), "run") {
        if parent.element_kind() != Kind::Paragraph {
            return Err(Error::new(
                Code::UnsupportedType,
                "RTF runs can only be added directly under a paragraph",
            )
            .with_format(FileFormat::Rtf));
        }
        return add_run_with_limits(file, parent, node, limits, replay);
    }
    if objects::accepts(&node) {
        return objects::add(file, parent, &node, limits);
    }
    if name_eq(node.kind_name(), "tab") {
        let paragraph = parent
            .body_paragraph()
            .and(parent.paragraph_position())
            .filter(|_| parent.element_kind() == Kind::Paragraph)
            .ok_or_else(|| {
                Error::new(
                    Code::UnsupportedType,
                    "RTF tab stops can only be added directly under a body paragraph",
                )
                .with_format(FileFormat::Rtf)
            })?;
        // Tab stops are kept in position order, as ODT keeps them; a
        // placement does not reorder them.
        return marks::add_tab(file, paragraph.get(), node.props(), limits);
    }
    if parent.element_kind() != Kind::Body {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF paragraphs can only be added directly under the body",
        )
        .with_format(FileFormat::Rtf));
    }
    if !name_eq(node.kind_name(), "p") && !name_eq(node.kind_name(), "paragraph") {
        return Err(
            Error::new(Code::UnsupportedElement, "unsupported RTF body element")
                .with_format(FileFormat::Rtf),
        );
    }
    let props = node.props();
    let mut run = RunFormatPatch::new();
    let mut tables = RunTables::new(&file.0.package);
    let properties = paragraph_fields(props, Some((file, &mut run, &mut tables)))?;
    let styled = !properties.appearance.is_empty();
    let mut appearance = appearance::parse(file, &properties, &mut tables)?;
    let text = properties.text.unwrap_or_default();
    if !run.is_empty() && text.is_empty() {
        return Err(Error::new(
            Code::MissingProperty,
            "RTF character formatting requires nonempty paragraph text",
        )
        .with_property_wire("text")
        .with_format(FileFormat::Rtf));
    }
    let count = file.0.package.paragraph_count();
    let position = add_position(file, count, node.placement())?;
    if lists::requested(&properties) {
        let previous = lists::previous(file, position, &properties);
        lists::Planner::default().plan(
            file,
            &mut tables,
            &properties,
            None,
            previous,
            &mut appearance,
        )?;
    }

    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let staged_bytes = text
        .len()
        .checked_add(PARAGRAPH_TEXT_BYTES)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    bound(
        LimitKind::StagedBytes,
        staged_bytes
            .saturating_add(tables.staged_bytes())
            .saturating_add(if styled {
                appearance::staged_bytes(&appearance)
            } else {
                0
            }),
        limits.max_staged_bytes(),
    )?;

    let mut edit = native_edit(file, limits)?;
    let native = if styled
        || properties.layout.is_some()
        || properties.alignment.is_some()
        || !run.is_empty()
    {
        tables.commit(edit, |edit| {
            edit.commit_styled_paragraph(Position::new(position), text, &appearance, run)
        })
    } else {
        edit.insert_paragraph(Position::new(position), text)
            .map_err(Error::from)?;
        edit.commit()
    }
    .map_err(|e| {
        if styled {
            appearance::refusal(e, appearance::key(&properties))
        } else {
            scripts::refusal(props, Error::from(e))
        }
    })?;

    Ok((
        publish_format(file, native, limits)?,
        paragraph_path(position),
    ))
}

/// Add one ordinary character run under a body paragraph through the native
/// source-preserving insertion transaction.
fn add_run_with_limits<'n>(
    file: &Rtf,
    parent: Node<'_>,
    node: NewNode<'n>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<(Commit, Path<'static>)> {
    let Some(paragraph) = parent.paragraph_position() else {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF run additions require a body paragraph",
        )
        .with_format(FileFormat::Rtf));
    };
    let Some(source_paragraph) = parent.body_paragraph() else {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF run additions require a body paragraph",
        )
        .with_format(FileFormat::Rtf));
    };
    let mut tables = RunTables::new(&file.0.package);
    let (text, patch) = run_add_properties(file, node.props(), &mut tables)?;
    let count = source_paragraph.runs().count();
    let run = run_add_position(file, paragraph, count, node.placement())?;

    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let staged_bytes = text
        .len()
        .checked_add(RUN_TEXT_BYTES)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    bound(
        LimitKind::StagedBytes,
        staged_bytes.saturating_add(tables.staged_bytes()),
        limits.max_staged_bytes(),
    )?;

    let mut edit = native_edit(file, limits)?;
    let mut insertion =
        litchi_rtf::edit::RunTextInsertion::new(paragraph, Position::new(run), text)
            .with_format(patch);
    if matches!(node.placement(), Some(Placement::After(_))) {
        insertion = insertion.beside_last_run();
    }
    if replay {
        insertion = insertion.with_plain_defaults();
    }
    let refused = |e| scripts::refusal(node.props(), Error::from(e));
    edit.insert_body_runs(&[insertion]).map_err(refused)?;
    let native = tables
        .commit(edit, litchi_rtf::edit::Edit::commit)
        .map_err(refused)?;

    Ok((
        publish_format(file, native, limits)?,
        run_path(paragraph, run),
    ))
}

pub(super) fn run_add_properties<'a>(
    file: &Rtf,
    props: &'a Props<'_>,
    tables: &mut RunTables,
) -> Result<(&'a str, RunFormatPatch)> {
    let text = run_text(props)?.ok_or_else(|| {
        Error::new(
            Code::MissingProperty,
            "RTF run additions require a `text` property",
        )
        .with_property_wire("text")
        .with_format(FileFormat::Rtf)
    })?;
    Ok((
        text,
        run_format_patch(file, props, Resources::default(), tables)?,
    ))
}

pub(super) fn run_add_position(
    file: &Rtf,
    paragraph: Position,
    count: usize,
    placement: Option<&Placement<'_>>,
) -> Result<usize> {
    let nav = Nav::new(file);
    let position = match placement {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => {
            let node = crate::path::resolve::get(&nav, path)?;
            run_sibling_position(node, paragraph)?
        },
        Some(Placement::After(path)) => {
            run_sibling_position(crate::path::resolve::get(&nav, path)?, paragraph)?
                .saturating_add(1)
        },
        Some(Placement::Into(path, position)) => {
            let node = crate::path::resolve::get(&nav, path)?;
            if node.element_kind() != Kind::Paragraph
                || node.paragraph_position() != Some(paragraph)
            {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "RTF run placements must stay within the supplied paragraph",
                )
                .with_format(FileFormat::Rtf));
            }
            position.map_or(count, Position::get)
        },
    };
    if position > count {
        return Err(Error::new(
            Code::OutOfRange,
            "the RTF run insertion position is outside the paragraph",
        )
        .with_format(FileFormat::Rtf));
    }
    Ok(position)
}

pub(super) fn run_sibling_position(node: Node<'_>, paragraph: Position) -> Result<usize> {
    if node.element_kind() != Kind::Run || node.paragraph_position() != Some(paragraph) {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF run placements require a run in the supplied paragraph",
        )
        .with_format(FileFormat::Rtf));
    }
    node.run_position().map(Position::get).ok_or_else(|| {
        Error::new(
            Code::UnsupportedType,
            "RTF run placement target has no source position",
        )
        .with_format(FileFormat::Rtf)
    })
}

fn add_position(file: &Rtf, count: usize, placement: Option<&Placement<'_>>) -> Result<usize> {
    let nav = Nav::new(file);
    let position = match placement {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => {
            paragraph_position(crate::path::resolve::get(&nav, path)?)?
        },
        Some(Placement::After(path)) => {
            paragraph_position(crate::path::resolve::get(&nav, path)?)?.saturating_add(1)
        },
        Some(Placement::Into(path, position)) => {
            let parent = crate::path::resolve::get(&nav, path)?;
            if parent.element_kind() != Kind::Body {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "RTF paragraphs can only be added within the body",
                )
                .with_format(FileFormat::Rtf));
            }
            position.map_or(count, Position::get)
        },
    };
    if position > count {
        return Err(Error::new(
            Code::OutOfRange,
            "the RTF paragraph insertion position is outside the body",
        )
        .with_format(FileFormat::Rtf));
    }
    Ok(position)
}

pub(super) fn paragraph_path(position: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("body"),
        Step::new("p").with(Predicate::Index(Position::new(position))),
    ])
}

pub(super) fn run_path(paragraph: Position, run: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("body"),
        Step::new("p").with(Predicate::Index(paragraph)),
        Step::new("r").with(Predicate::Index(Position::new(run))),
    ])
}
