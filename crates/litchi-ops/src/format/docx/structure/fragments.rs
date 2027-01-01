//! Structural edits whose endpoints are visible through different owners.
//! Resolve both slots before changing either one, keeping each wrapper in place.

use super::super::{
    Docx, DocxEditor,
    element::{path_with, refusal, structural_path},
    main_part::splice,
    nested::parent_node,
    node::{Node, Value},
    spec::Kind,
    write::{Commit, WorkEdit},
};
use super::{new_run, resolve_path};
use crate::{Error, NewNode, Placement, Result};
use litchi_core::{FileFormat, Position, selector::Path};
use litchi_docx::document::{ElementPath, RunAnchor, Snapshot};
use litchi_ooxml_common::mce::InScopeNamespaces;
use std::ops::Range;

#[derive(PartialEq, Eq)]
struct Fragment {
    paragraph: ElementPath,
    run: Option<Position>,
}

// A wrapper may add declarations for its own properties. Only bindings
// that a travelling fragment could use have to agree. Prefixes may also
// occur in attribute values (e.g. mc:Ignorable), including as references.
pub(super) fn compatible_scopes(
    a: &InScopeNamespaces,
    b: &InScopeNamespaces,
    first: &[u8],
    second: &[u8],
) -> bool {
    if a == b {
        return true;
    }
    use quick_xml::events::Event;
    let same = |prefix: &[u8]| a.namespace(prefix) == b.namespace(prefix);
    if !same(b"") {
        return false;
    }
    for xml in [first, second] {
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            let tag = match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag)) => tag,
                Ok(Event::Eof) => break,
                Ok(_) => continue,
                Err(_) => return false,
            };
            if tag.name().prefix().is_some_and(|p| !same(p.into_inner())) {
                return false;
            }
            for attr in tag.attributes() {
                let Ok(attr) = attr else { return false };
                if attr.key.prefix().is_some_and(|p| !same(p.into_inner()))
                    || memchr::memmem::find(&attr.value, b"&#").is_some()
                    || attr.value.split(u8::is_ascii_whitespace).any(|token| {
                        let prefix = token.split(|c| *c == b':').next().unwrap_or_default();
                        !same(prefix)
                    })
                {
                    return false;
                }
            }
        }
    }
    true
}

/// Report the visible path, which also identifies the containing cell or
/// control when several paragraphs share the same physical ordinal.
#[cold]
fn at_target(node: &Node<'_>, error: litchi_docx::document::Error) -> Error {
    if matches!(
        error,
        litchi_docx::document::Error::Refused {
            reason: litchi_docx::document::Refusal::OpenRange,
            ..
        }
    ) && node.kind == Kind::Paragraph
    {
        return error.into();
    }
    let litchi_docx::document::Error::Refused { reason, .. } = error else {
        return error.into();
    };
    Error::new(
        crate::error::refusal_code(reason.kind()),
        format!("Cannot edit {} because {reason}", node.canonical_path()),
    )
    .with_format(FileFormat::Docx)
}

impl Fragment {
    fn of(node: &Node<'_>) -> Result<Self> {
        match node.kind {
            Kind::Paragraph => Ok(Self {
                paragraph: structural_path(node)?,
                run: None,
            }),
            Kind::Run => {
                let parent = parent_node(node.docx, node)?;
                let step = node
                    .address
                    .steps()
                    .last()
                    .ok_or_else(|| refusal("missing run address"))?;
                Ok(Self {
                    paragraph: structural_path(&parent)?,
                    run: Some(Position::new(step.ordinal as usize)),
                })
            },
            _ => Err(refusal(
                "select two paragraphs or two runs in the document body",
            )),
        }
    }

    fn range(&self, source: &Snapshot, node: &Node<'_>) -> Result<Range<usize>> {
        source
            .movable_range(&self.paragraph, self.run)
            .map_err(|e| at_target(node, e))
    }
}

impl WorkEdit {
    // A nested move can cross an invisible wrapper boundary. The returned
    // physical path identifies the destination even after sibling shifts.
    pub(in super::super) fn check_moved_scope(
        &self,
        source: &ElementPath,
        moved: &ElementPath,
    ) -> Result<()> {
        let (before, after) = match self {
            Self::Eager(edit) => (edit.source()?, edit.projected()?),
            Self::Source(edit) => (edit.source()?, edit.projected()?),
        };
        let from = before.element_range(source)?;
        let to = after.element_range(moved)?;
        let scope = |snapshot: &Snapshot, at| {
            InScopeNamespaces::at_offset(snapshot.xml_bytes(), at, &Default::default())
                .map_err(litchi_docx::Error::from)
        };
        if !compatible_scopes(
            &scope(&before, from.start)?,
            &scope(&after, to.start)?,
            &before.xml_bytes()[from],
            &[],
        ) {
            return Err(refusal(
                "the moved content inherits different namespaces. Choose positions with the same bindings",
            ));
        }
        Ok(())
    }
}

impl Docx {
    pub(in super::super) fn exchange_fragments(
        &self,
        editor: DocxEditor,
        left: &Node<'_>,
        right: &Node<'_>,
        placement: Option<&Placement<'_>>,
        budget: usize,
    ) -> Result<Commit> {
        if placement.is_none() {
            match (left.kind, right.kind) {
                (Kind::Table, Kind::Paragraph | Kind::Table) => {
                    return self.swap_table(editor, left, right, budget);
                },
                (Kind::Paragraph, Kind::Table) => {
                    return self.swap_table(editor, right, left, budget);
                },
                _ => {},
            }
        }
        if left.kind != right.kind {
            return Err(refusal("select two paragraphs or two runs"));
        }
        let a = Fragment::of(left)?;
        let b = Fragment::of(right)?;
        self.change_main(editor, budget, 1, |xml, _, source, _| {
            let left = a.range(source, left)?;
            if a == b {
                return Ok(xml.clone());
            }
            let (destination, replacement) = if let Some(placement) = placement {
                let ordinal = b.run.ok_or_else(|| refusal("choose a run to move before or after"))?;
                let anchor = if matches!(placement, Placement::Before(_)) {
                    RunAnchor::Before(ordinal)
                } else {
                    RunAnchor::After(ordinal)
                };
                let (at, _) = source.adjacent_run_slot(&b.paragraph, anchor).map_err(|e| at_target(right, e))?;
                (at..at, Vec::new())
            } else {
                let right = b.range(source, right)?;
                (right.clone(), xml[right].to_vec())
            };
            let scope = |at| {
                InScopeNamespaces::at_offset(xml, at, &Default::default())
                    .map_err(litchi_docx::Error::from)
            };
            if !compatible_scopes(
                &scope(left.start)?,
                &scope(destination.start)?,
                &xml[left.clone()],
                &replacement,
            ) {
                return Err(refusal(
                    "the fragments inherit different namespaces. Choose positions with the same bindings",
                ));
            }
            let fragment = xml[left.clone()].to_vec();
            splice(xml, vec![(left, replacement), (destination, fragment)], budget)
        })
    }

    pub(in super::super) fn remove_wrapped_runs(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        budget: usize,
    ) -> Result<Commit> {
        self.change_main(editor, budget, nodes.len(), |xml, _, source, _| {
            let mut edits = Vec::with_capacity(nodes.len());
            for node in nodes {
                edits.push((Fragment::of(node)?.range(source, node)?, Vec::new()));
            }
            edits.sort_unstable_by_key(|(range, _)| range.start);
            edits.dedup_by_key(|(range, _)| range.start);
            splice(xml, edits, budget)
        })
    }

    pub(in super::super) fn add_beside_run(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        anchor: &Node<'_>,
        budget: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let paragraph = parent_node(self, anchor)?;
        if (anchor.kind != Kind::Run && !matches!(anchor.value, Value::Object(_)))
            || (parent.kind == Kind::Paragraph
                && path_with(parent, None) != path_with(&paragraph, None))
        {
            return Err(refusal(
                "choose a run or embedded equation in the paragraph that receives the new run",
            ));
        }
        let position = Position::new(
            anchor
                .address
                .steps()
                .last()
                .ok_or_else(|| refusal("missing run address"))?
                .ordinal as usize,
        );
        let path = structural_path(&paragraph)?;
        let run = new_run(node.props(), self.covers_fill(node.props(), &paragraph)?)?;
        let mut ordinal = position;
        let commit = self.change_main(editor, budget, 1, |xml, _, source, _| {
            let position = if let Value::Object(object) = &anchor.value {
                source.equation_object_run(&path, position, &object.object)?
                    .ok_or_else(|| refusal("the embedded equation has no separate run. Choose a neighbouring run as the anchor"))?
            } else {
                position
            };
            let at = if matches!(node.placement(), Some(Placement::After(_))) {
                RunAnchor::After(position)
            } else {
                RunAnchor::Before(position)
            };
            let (offset, inserted) = match at {
                RunAnchor::Before(run) if parent.kind == Kind::Paragraph => {
                    source.before_paragraph_run(&path, run)
                },
                RunAnchor::After(run) if parent.kind == Kind::Paragraph => {
                    source.after_paragraph_run(&path, run)
                },
                _ => source.adjacent_run_slot(&path, at),
            }
            .map_err(|e| at_target(anchor, e))?;
            ordinal = inserted;
            splice(
                xml,
                vec![(
                    offset..offset,
                    source
                        .standalone_run(&run)
                        .map_err(|e| at_target(anchor, e))?,
                )],
                budget,
            )
        })?;
        Ok((commit, path_with(&paragraph, Some((Kind::Run, ordinal)))))
    }

    pub(super) fn add_link_run(
        &self,
        editor: DocxEditor,
        link: &Node<'_>,
        node: &NewNode<'_>,
        budget: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let paragraph = parent_node(self, link)?;
        let path = structural_path(link)?;
        let index = match node.placement() {
            None | Some(Placement::End) => None,
            Some(Placement::Start) => Some(Position::new(0)),
            Some(Placement::Position(at)) => Some(*at),
            Some(Placement::Before(at) | Placement::After(at)) => {
                let target = resolve_path(self, at)?;
                if target.kind != Kind::Run
                    || structural_path(&target)?
                        .split_last()
                        .is_none_or(|(owner, _)| owner != path)
                {
                    return Err(refusal("choose a direct run in the destination hyperlink"));
                }
                return self.add_beside_run(editor, link, node, &target, budget);
            },
            Some(Placement::Into(owner, index)) => {
                if structural_path(&resolve_path(self, owner)?)? != path {
                    return Err(refusal("the placement parent must match the hyperlink"));
                }
                *index
            },
        };
        let run = new_run(node.props(), self.covers_fill(node.props(), &paragraph)?)?;
        let mut edit = WorkEdit::from(editor)?;
        let ordinal = match &mut edit {
            WorkEdit::Eager(edit) => edit.insert_hyperlink_run(&path, index, &run),
            WorkEdit::Source(edit) => edit.insert_hyperlink_run(&path, index, &run),
        }
        .map_err(|e| at_target(link, e))?;
        Ok((
            edit.commit(self)?,
            path_with(&paragraph, Some((Kind::Run, ordinal))),
        ))
    }
}
