//! Resolve mutation selections without mixing target families.

use super::super::{Kind, node::Item};
use super::{
    Batch, Code, Error, FileFormat, LimitKind, Nav, Node, Position, Result, Rtf, TargetArg,
    TransactionError, append_paragraph, append_run, coalesce, destination, marks, resolve_exact,
};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum MutationKind {
    Paragraph,
    Run,
    Destination,
    Picture,
    Mark,
}

pub(super) enum MutationTargets {
    Paragraph(Batch<Position>),
    Run(Batch<(Position, Position)>),
    /// Retained destination stories: cells, header/footer paragraphs, notes
    /// and comments.
    Destination(Batch<destination::Target>),
    /// Native picture indices.
    Picture(Batch<usize>),
    /// Sections, bookmarks, fields, tables of contents and tab stops.
    Mark(Batch<marks::Target>),
}

/// The mutation family of `node`, or `None` when it is not a mutation target.
fn mutation_kind(node: &Node<'_>) -> Option<MutationKind> {
    match node.element_kind() {
        Kind::Paragraph if node.body_paragraph().is_some() => Some(MutationKind::Paragraph),
        Kind::Run if node.paragraph_position().is_some() => Some(MutationKind::Run),
        Kind::Picture if node.paragraph_position().is_some() => Some(MutationKind::Picture),
        Kind::Ole
        | Kind::FormField
        | Kind::Section
        | Kind::Bookmark
        | Kind::Hyperlink
        | Kind::Field
        | Kind::Toc
        | Kind::Tab => marks::Target::of(node).map(|_| MutationKind::Mark),
        _ => destination::Target::of(node).map(|_| MutationKind::Destination),
    }
}

/// Resolve the complete mutation target in one bounded walk. A query that
/// mixes target families (body paragraphs, runs, retained destination
/// stories, pictures) is rejected while it is being collected, so the
/// selector is traversed once and no partially resolved native batch can be
/// published.
#[inline(never)]
pub(super) fn resolve_mutation_targets(
    file: &Rtf,
    target: &TargetArg<'_>,
    maximum: usize,
    unsupported_kind: Code,
    selected: &mut dyn FnMut(Node<'_>),
) -> Result<MutationTargets> {
    let mut kind = None;
    let mut paragraphs = Vec::new();
    let mut runs = Vec::new();
    let mut destinations = Vec::new();
    let mut pictures = Vec::new();
    let mut mark_targets = Vec::new();

    let mut append = |node: Node<'_>| -> Result<()> {
        let Some(current) = mutation_kind(&node) else {
            // Projected native concepts the editor cannot change yet are
            // capability gaps; structural containers are the wrong type.
            let code = match node.element_kind() {
                Kind::Document | Kind::Body => unsupported_kind,
                _ => Code::UnsupportedCapability,
            };
            return Err(Error::new(
                code,
                "RTF mutations target paragraphs, runs, table cells, header/footer stories, notes, comments or pictures",
            )
            .with_format(FileFormat::Rtf));
        };
        if let Some(previous) = kind {
            if previous != current {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "RTF mutations cannot mix body paragraph, run, destination-story and picture targets",
                )
                .with_format(FileFormat::Rtf));
            }
        } else {
            kind = Some(current);
        }
        match current {
            MutationKind::Paragraph => append_paragraph(&mut paragraphs, node, maximum)?,
            MutationKind::Run => append_run(&mut runs, node, maximum)?,
            MutationKind::Destination => {
                destination::append(&mut destinations, &node, maximum)?;
            },
            MutationKind::Picture => destination::append_picture(&mut pictures, &node, maximum)?,
            MutationKind::Mark => marks::append(&mut mark_targets, &node, maximum)?,
        }
        selected(node);
        Ok(())
    };

    if let Some(path) = target.path() {
        // An exact destination-story path resolves straight to its native
        // story; a miss takes the generic route for its canonical error.
        if !path.raw
            && path.is_absolute()
            && maximum != 0
            && let Some(coalesce::Target::DestinationPath(direct)) =
                coalesce::direct_target(path.path())
            && let Ok(target) = destination::resolve(file, direct)
        {
            file.check_source()?;
            return Ok(MutationTargets::Destination(Batch::One(target)));
        }
        // An exact path names one node: classify it without collecting.
        let node = resolve_exact(file, path)?;
        if maximum == 0 {
            return Err(TransactionError::Limit {
                kind: LimitKind::ExpandedTargets,
                observed: 1,
                maximum,
            }
            .into());
        }
        let single = match mutation_kind(&node) {
            Some(MutationKind::Paragraph) => node
                .paragraph_position()
                .map(|position| MutationTargets::Paragraph(Batch::One(position))),
            Some(MutationKind::Run) => node
                .paragraph_position()
                .zip(node.run_position())
                .map(|target| MutationTargets::Run(Batch::One(target))),
            Some(MutationKind::Destination) => destination::Target::of(&node)
                .map(|target| MutationTargets::Destination(Batch::One(target))),
            Some(MutationKind::Picture) => match node.item {
                Item::Picture { index, .. } => Some(MutationTargets::Picture(Batch::One(index))),
                _ => None,
            },
            Some(MutationKind::Mark) => {
                marks::Target::of(&node).map(|target| MutationTargets::Mark(Batch::One(target)))
            },
            None => None,
        };
        if let Some(single) = single {
            selected(node);
            file.check_source()?;
            return Ok(single);
        }
        append(node)?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(Error::new(
                Code::InvalidSelector,
                "the RTF mutation selector contains an unsupported predicate",
            )
            .with_format(FileFormat::Rtf));
        }
        for node in walk {
            append(node?)?;
        }
    } else {
        return Err(
            Error::new(Code::InvalidArgument, "the RTF mutation target is empty")
                .with_format(FileFormat::Rtf),
        );
    }

    file.check_source()?;
    match kind {
        Some(MutationKind::Paragraph) if !paragraphs.is_empty() => {
            paragraphs.sort_unstable();
            paragraphs.dedup();
            Ok(MutationTargets::Paragraph(Batch::Many(paragraphs)))
        },
        Some(MutationKind::Run) if !runs.is_empty() => {
            runs.sort_unstable();
            runs.dedup();
            Ok(MutationTargets::Run(Batch::Many(runs)))
        },
        Some(MutationKind::Destination) if !destinations.is_empty() => {
            destinations.sort_unstable();
            destinations.dedup();
            Ok(MutationTargets::Destination(Batch::Many(destinations)))
        },
        Some(MutationKind::Picture) if !pictures.is_empty() => {
            pictures.sort_unstable();
            pictures.dedup();
            Ok(MutationTargets::Picture(Batch::Many(pictures)))
        },
        Some(MutationKind::Mark) if !mark_targets.is_empty() => {
            mark_targets.sort_unstable();
            mark_targets.dedup();
            Ok(MutationTargets::Mark(Batch::Many(mark_targets)))
        },
        Some(_) | None => Err(Error::new(
            Code::ZeroMatches,
            "the RTF mutation selector matched no paragraph or run",
        )
        .with_format(FileFormat::Rtf)),
    }
}
