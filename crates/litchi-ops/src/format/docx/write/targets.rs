//! Resolve each selected DOCX node to its native edit position.

use super::super::{nav, nested, node};
use super::{
    Assignment, Code, Commit, Docx, DocxEditor, Error, Few, FileFormat, Kind, Node, Position,
    Props, Result, Selection, Target, TargetKind, WorkEdit, admit_assignments, element,
    paragraph_runs, property_error,
};

pub(super) fn admit_targets(nodes: &[Node<'_>]) -> Result<Few<Target>> {
    let mut targets = Few::with_capacity(nodes.len());
    // Every node comes from one resolve_targets call on one immutable owner.
    // Cache only within this admission; later operations may have a new body.
    let mut body = None;
    for node in nodes {
        let kind = match node.element_kind() {
            Kind::Paragraph => TargetKind::Paragraph,
            Kind::Run => TargetKind::Run,
            Kind::Hyperlink => TargetKind::Hyperlink,
            Kind::Cell if !nav::load_body(node.docx)?.raw_positions_proven() => {
                return Err(element::refusal(
                    "resolve markup compatibility branches (AlternateContent) before editing the cell",
                ));
            },
            Kind::Cell => TargetKind::Cell,
            Kind::Table => TargetKind::Table,
            Kind::Row => TargetKind::Row,
            _ => {
                return Err(Error::new(
                    Code::UnsupportedElement,
                    "the DOCX write target must be a paragraph, run, hyperlink, cell, table or row",
                )
                .with_format(FileFormat::Docx));
            },
        };
        let selection = match kind {
            TargetKind::Paragraph | TargetKind::Run => {
                match node.write_selection_cached(&mut body) {
                    Ok(selection) => Selection::Body(selection),
                    // Not a direct-body paragraph or direct run: try the
                    // element path, which proves nested positions itself.
                    Err(error) if error.code() == Code::UnsupportedCapability => {
                        match element::element_path(node) {
                            Ok(path) => Selection::Element(path),
                            Err(error) if node.kind == Kind::Run => {
                                let parent = nested::parent_node(node.docx, node)?;
                                let node::Value::Paragraph { paragraph, .. } = &parent.value else {
                                    return Err(error);
                                };
                                let ordinal = Position::new(
                                    node.address.steps().last().ok_or(error)?.ordinal as usize,
                                );
                                if !matches!(
                                    paragraph.run_location(ordinal)?,
                                    Some(litchi_docx::paragraph::RunLocation::Wrapped(_))
                                ) {
                                    return Err(element::refusal(
                                        "the selected run has no editable owner",
                                    ));
                                }
                                Selection::Wrapped(element::element_path(&parent)?, ordinal)
                            },
                            Err(error) => return Err(error),
                        }
                    },
                    Err(error) => return Err(error),
                }
            },
            TargetKind::Hyperlink | TargetKind::Cell | TargetKind::Table | TargetKind::Row => {
                Selection::Element(element::element_path(node)?)
            },
        };
        targets.push(Target { selection, kind });
    }
    let first = targets[0].kind;
    if targets.iter().any(|target| target.kind != first)
        && !targets
            .iter()
            .all(|t| matches!(t.kind, TargetKind::Paragraph | TargetKind::Run))
    {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "one DOCX mutation cannot mix target kinds",
        )
        .with_format(FileFormat::Docx));
    }
    Ok(targets)
}

/// A selector walks in document order. Resolve the run keys independently
/// of the paragraph keys (e.g. direction writes rtl on a run and bidi on
/// a paragraph). The ordinary setter will admit the paragraph keys.
pub(super) fn mixed_runs<'a>(
    doc: &Docx,
    nodes: &mut Few<Node<'_>>,
    props: &'a Props<'_>,
) -> Result<Option<Vec<Assignment<'a>>>> {
    let Few::Many(nodes) = nodes else {
        return Ok(None);
    };
    if !nodes
        .iter()
        .all(|node| matches!(node.kind, Kind::Paragraph | Kind::Run))
        || nodes.iter().all(|node| node.kind == nodes[0].kind)
    {
        return Ok(None);
    }
    let mut runs = admit_assignments(TargetKind::Run, props)?;
    let paragraphs = admit_assignments(TargetKind::Paragraph, props)?;
    for assignments in [&runs, &paragraphs] {
        for (i, a) in assignments.iter().enumerate() {
            if assignments[..i]
                .iter()
                .any(|b| b.entry.spec.name == a.entry.spec.name)
            {
                return Err(property_error(
                    Error::new(Code::InvalidValue, "supply each DOCX property once"),
                    &a.key,
                ));
            }
        }
    }
    // Paragraph-wide character formatting already includes its own runs.
    // Only discard a descendant when every assignment covers it.
    let covered = paragraphs.iter().all(|a| {
        a.setter().paragraph_run()
            && runs
                .iter()
                .any(|b| b.setter() == a.setter() && b.key == a.key)
    });
    let text = runs.iter().find(|a| a.setter().is_text());
    if covered || text.is_some() {
        let mut parent = None;
        let mut overlap = false;
        nodes.retain(|node| {
            if node.kind == Kind::Paragraph {
                parent = Some(node.address.clone());
            } else if parent
                .as_ref()
                .is_some_and(|p| node.address.steps().starts_with(p.steps()))
            {
                overlap = true;
                return !covered;
            }
            true
        });
        if overlap && let Some(a) = text {
            return Err(property_error(
                Error::new(
                    Code::UnsupportedProperty,
                    "replacing a paragraph's text can remove its runs. Select the paragraph or its runs separately",
                ),
                &a.key,
            ));
        }
        if nodes.iter().all(|n| n.kind == Kind::Paragraph) {
            return Ok(None);
        }
    }
    doc.resolve_effects(nodes, &mut runs, None)?;
    doc.resolve_style_names(&mut runs)?;
    Ok(Some(runs.into_iter().collect()))
}

impl Docx {
    pub(super) fn set_mixed(
        &self,
        editor: DocxEditor,
        targets: &[Target],
        paragraphs: &[Assignment<'_>],
        runs: &[Assignment<'_>],
        command: bool,
        budget: usize,
    ) -> Result<Commit> {
        self.owner().check_source()?;
        let mut edit = WorkEdit::from(editor)?;
        // Direction leaves run identities intact. With a wrapper present,
        // write the direct run changes in the same splice, as a run-only
        // selector would, instead of rebuilding the document for each one.
        let group = matches!(runs, [a] if a.setter() == super::Setter::RunDirection)
            && targets
                .iter()
                .any(|t| matches!(t.selection, Selection::Wrapped(..)));
        let mut deferred = Vec::new();
        for target in targets {
            if matches!(target.selection, Selection::Wrapped(..))
                || group
                    && matches!(
                        target.selection,
                        Selection::Body(node::WriteSelection::Run { .. })
                    )
            {
                deferred.push(target.clone());
                continue;
            }
            let keys = if target.kind == TargetKind::Paragraph {
                paragraphs
            } else {
                runs
            };
            for a in keys {
                edit.apply_with_policy(target, a, command)
                    .map_err(|e| paragraph_runs::refused(e, a))?;
            }
        }
        if deferred.is_empty() {
            return edit.commit(self);
        }
        // The wrapped-run editor splices the projected XML. It publishes
        // that and the ordinary edits as a single change of the main part.
        let editor = match edit {
            WorkEdit::Source(e) => DocxEditor::Source(e),
            WorkEdit::Eager(e) => DocxEditor::Edit(e),
        };
        self.set_wrapped_runs(editor, &deferred, runs, command, budget, targets.len())
    }
}
