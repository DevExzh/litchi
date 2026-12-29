//! Structural edits whose endpoints are visible through different owners.
//! Resolve both slots before changing either one, keeping each wrapper in place.

use super::super::{
    Docx, DocxEditor,
    element::{path_with, refusal, structural_path},
    main_part::splice,
    nested::parent_node,
    node::Node,
    spec::Kind,
    write::{Commit, WorkEdit},
};
use super::{new_run, resolve_path};
use crate::{NewNode, Placement, Result};
use litchi_core::{Position, selector::Path};
use litchi_docx::document::{ElementPath, RunAnchor, Snapshot};
use litchi_docx::paragraph::RunLocation;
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
fn compatible_scopes(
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

    fn range(&self, source: &Snapshot) -> Result<Range<usize>> {
        Ok(source.movable_range(&self.paragraph, self.run)?)
    }
}

impl Docx {
    pub(in super::super) fn wrapped_anchor(
        paragraph: &litchi_docx::Paragraph,
        anchor: &Node<'_>,
    ) -> Result<bool> {
        if anchor.kind != Kind::Run {
            return Ok(false);
        }
        let step = anchor
            .address
            .steps()
            .last()
            .ok_or_else(|| refusal("missing run address"))?;
        Ok(matches!(
            paragraph.run_location(Position::new(step.ordinal as usize))?,
            Some(RunLocation::Hyperlink(..) | RunLocation::Wrapped(_))
        ))
    }

    pub(in super::super) fn exchange_fragments(
        &self,
        editor: DocxEditor,
        left: &Node<'_>,
        right: &Node<'_>,
        placement: Option<&Placement<'_>>,
        budget: usize,
    ) -> Result<Commit> {
        if left.kind != right.kind {
            return Err(refusal("select two paragraphs or two runs"));
        }
        let a = Fragment::of(left)?;
        let b = Fragment::of(right)?;
        self.change_main(editor, budget, 1, |xml, _, source, _| {
            let left = a.range(source)?;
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
                let (at, _) = source.adjacent_run_slot(&b.paragraph, anchor)?;
                (at..at, Vec::new())
            } else {
                let right = b.range(source)?;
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
                edits.push((Fragment::of(node)?.range(source)?, Vec::new()));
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
        if anchor.kind != Kind::Run
            || path_with(parent, None) != path_with(&parent_node(self, anchor)?, None)
        {
            return Err(refusal(
                "choose a run in the paragraph that receives the new run",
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
        let at = if matches!(node.placement(), Some(Placement::After(_))) {
            RunAnchor::After(position)
        } else {
            RunAnchor::Before(position)
        };
        let path = structural_path(parent)?;
        let run = new_run(node.props(), self.covers_fill(node.props(), parent)?)?;
        let mut ordinal = position;
        let commit = self.change_main(editor, budget, 1, |xml, _, source, _| {
            let (offset, inserted) = source.adjacent_run_slot(&path, at)?;
            ordinal = inserted;
            splice(
                xml,
                vec![(offset..offset, source.standalone_run(&run)?)],
                budget,
            )
        })?;
        Ok((commit, path_with(parent, Some((Kind::Run, ordinal)))))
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
                return self.add_beside_run(editor, &paragraph, node, &target, budget);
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
        let source = match &edit {
            WorkEdit::Eager(edit) => edit.source()?,
            WorkEdit::Source(edit) => edit.source()?,
        };
        let (at, ordinal) = source.hyperlink_run_slot(&path, index)?;
        edit.insert_run_at(&path, at, &run)?;
        Ok((
            edit.commit(self)?,
            path_with(&paragraph, Some((Kind::Run, ordinal))),
        ))
    }
}
