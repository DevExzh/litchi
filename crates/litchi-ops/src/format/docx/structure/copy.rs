//! Same-document copies keep the source markup and shared styles. Only
//! identities owned by a copied element are rewritten.
mod identity;
mod notes;
mod relocate;
mod stories;
pub(in crate::format::docx) use identity::Reserved;
use stories::{Owner, Paste};

use super::super::{
    Docx, DocxEditor, Kind, Node,
    control::{Ancestors, Ids},
    element::{path_with, run_locations, structural_path},
    main_part::splice,
    nav::Nav,
    nested::{block_anchor, parent_node, sibling_position, visible_child},
    node::Value,
    story::added_position,
    write::Commit,
};
use super::transfer::refusal;
use super::{fragments::compatible_scopes, resolve_path};
use crate::{IntoTarget as _, NewNode, PathArg, Placement, Result, transaction::SemanticLimits};
use litchi_core::{Position, selector::Path};
use litchi_docx::document::{ElementAnchor, ElementPath, ElementStep};
use litchi_ooxml_common::mce::InScopeNamespaces;

fn related_bytes(
    doc: &Docx,
    graph: Option<&litchi_docx::opc::Edit>,
    owners: &[&Owner],
) -> Result<usize> {
    let Some(graph) = graph else { return Ok(0) };
    let package = doc.property_package()?;
    let before = package.opc_package();
    let after = graph.package();
    let mut bytes = 0;
    for part in after
        .iter_parts()
        .filter(|p| !before.contains_part(p.partname()))
    {
        bytes += part.payload_len()? + part.rels().to_xml().len();
    }
    for owner in owners {
        let name = match owner.part() {
            Some(name) => name,
            None => before.main_document_part()?.partname(),
        };
        bytes += before.get_part(name)?.rels().to_xml().len()
            + after.get_part(name)?.rels().to_xml().len();
    }
    Ok(bytes)
}

fn check_container(parent: &Node<'_>, container: &ElementPath, moving_control: bool) -> Result<()> {
    if !matches!(
        parent.kind,
        Kind::Body
            | Kind::Cell
            | Kind::Sdt
            | Kind::TextBox
            | Kind::Header
            | Kind::Footer
            | Kind::Footnote
            | Kind::Endnote
    ) {
        return Err(refusal(
            "choose the body, a cell, a story or a block control for this block",
        ));
    }
    if parent.kind == Kind::Sdt {
        if matches!(container.steps(), [.., ElementStep::Paragraph(_), _]) {
            return Err(refusal(
                "choose a block content control instead of an inline control",
            ));
        }
        let control = parent
            .own_block()
            .ok_or_else(|| refusal("choose a block content control"))?
            .indexed()?
            .content_control()
            .ok_or_else(|| refusal("choose a block content control"))?;
        if moving_control && control.lock()?.locks_control() {
            return Err(refusal("unlock the content control before moving it"));
        }
        Ancestors {
            adding: false,
            structural: true,
            bound: false,
        }
        .visit(&control)?;
    }
    Ok(())
}

impl Docx {
    #[inline(never)]
    pub(super) fn copy_element(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        source: &str,
        node: &NewNode<'_>,
        command: bool,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let budget = limits.max_snapshot_bytes();
        let original = resolve_path(self, &PathArg::parse(source)?)?;
        let kind = original.kind;
        super::overrides::check(kind, node.props())?;
        let snapshot = editor.transfer_source()?;
        drop(editor);
        let drawing = matches!(kind, Kind::Picture | Kind::Chart | Kind::Ole);
        let direct = |run: Option<Position>| {
            run.ok_or_else(|| {
                refusal("choose a drawing in its own direct run, or copy its entire paragraph")
            })
        };
        let block = matches!(kind, Kind::Paragraph | Kind::Table);
        let (donor, receiver) = if block {
            (Owner::of(&original)?, Owner::of(parent)?)
        } else {
            (Owner::Main, Owner::Main)
        };
        let path = if drawing {
            let p = structural_path(&parent_node(self, &original)?)?;
            let ordinal = original
                .address
                .steps()
                .last()
                .ok_or_else(|| refusal("missing drawing position"))?
                .ordinal as usize;
            let slots = snapshot.drawing_runs(&p, kind.type_name())?;
            p.child(ElementStep::Run(direct(
                slots.get(ordinal).copied().flatten(),
            )?))
        } else {
            donor.path(&original)?
        };
        let container = receiver.path(parent)?;
        if block {
            check_container(parent, &container, false)?;
        }
        let (anchor, ordinal) = match (kind, &parent.value) {
            (Kind::Paragraph | Kind::Table | Kind::Sdt, _)
                if parent.kind == Kind::Body || block =>
            {
                if kind == Kind::Sdt && matches!(path.steps(), [.., ElementStep::Paragraph(_), _]) {
                    return Err(refusal(
                        "choose a block content control to copy into the body",
                    ));
                }
                let anchor = match node.placement() {
                    Some(p @ (Placement::Before(target) | Placement::After(target)))
                        if !matches!(receiver, Owner::Main) =>
                    {
                        let sibling = resolve_path(self, target)?;
                        if path_with(&parent_node(self, &sibling)?, None) != path_with(parent, None)
                        {
                            return Err(refusal("choose an anchor in the receiving story"));
                        }
                        let (owner, step) = receiver
                            .path(&sibling)?
                            .split_last()
                            .ok_or_else(|| refusal("select a sibling block"))?;
                        if owner != container {
                            return Err(refusal("choose a direct sibling block"));
                        }
                        if matches!(p, Placement::Before(_)) {
                            ElementAnchor::Before(step)
                        } else {
                            ElementAnchor::After(step)
                        }
                    },
                    _ => block_anchor(self, parent, &container, node.placement(), None)?,
                };
                (anchor, None)
            },
            (Kind::Row, Value::Table(_)) => {
                if path
                    .steps()
                    .split_last()
                    .is_none_or(|(_, p)| p != container.steps())
                {
                    return Err(refusal(
                        "copy the row within its own table to keep the grid",
                    ));
                }
                let rows = Nav::rows(parent)?;
                let count = rows.len();
                let at =
                    sibling_position(self, parent, kind, count, node.placement())?.unwrap_or(count);
                let anchor = if let Some(next) = rows.get(at) {
                    for cell in next.cells()?.iter() {
                        if cell.properties()?.vertical_merge
                            == Some(litchi_docx::properties::Merge::Continue)
                        {
                            return Err(refusal(
                                "insert before or after the vertically merged rows",
                            ));
                        }
                    }
                    ElementAnchor::Before(ElementStep::Row(Position::new(at)))
                } else {
                    ElementAnchor::End
                };
                (anchor, Some(Position::new(at)))
            },
            (_, Value::Paragraph { .. }) if drawing => {
                let slots = snapshot.drawing_runs(&container, kind.type_name())?;
                let at = sibling_position(self, parent, kind, slots.len(), node.placement())?
                    .unwrap_or(slots.len());
                let anchor = match slots.get(at) {
                    Some(pos) => ElementAnchor::Before(ElementStep::Run(direct(*pos)?)),
                    None => ElementAnchor::End,
                };
                (anchor, Some(Position::new(at)))
            },
            (Kind::Hyperlink, Value::Paragraph { paragraph, .. }) => {
                let count = super::super::nav::inlines(self, paragraph)?
                    .iter()
                    .filter(|i| matches!(i, litchi_docx::Inline::Hyperlink(_)))
                    .count();
                let at =
                    sibling_position(self, parent, kind, count, node.placement())?.unwrap_or(count);
                let anchor = if at == count {
                    ElementAnchor::End
                } else {
                    ElementAnchor::Before(ElementStep::Hyperlink(Position::new(at)))
                };
                (anchor, Some(Position::new(at)))
            },
            (Kind::Run, Value::Paragraph { paragraph, .. }) => {
                let runs = run_locations(self, paragraph)?;
                let at = sibling_position(self, parent, kind, runs.len(), node.placement())?
                    .unwrap_or(runs.len());
                let anchor = match runs.get(at).map(Vec::as_slice) {
                    None => ElementAnchor::End,
                    Some([step @ ElementStep::Run(_)]) => ElementAnchor::Before(*step),
                    _ => return Err(refusal("choose a direct run as the copy destination")),
                };
                (anchor, Some(Position::new(at)))
            },
            _ => {
                return Err(refusal(
                    "copy a block into a block container, a run, link or object to a paragraph or a row within its table",
                ));
            },
        };
        let xml = snapshot.shared_xml()?;
        let origin = donor.source(self, &snapshot)?;
        let span = origin.copy_range(&path)?;
        let source =
            InScopeNamespaces::at_offset(origin.xml_bytes(), span.start, &Default::default())
                .map_err(litchi_docx::Error::from)?;
        let mut plan = identity::Copy::new(&donor, &receiver);
        let mut fragment = plan.duplicate(
            self,
            &xml,
            &origin.xml_bytes()[span],
            &source,
            origin.word_namespace(),
            kind,
        )?;
        if !matches!((&donor, &receiver), (Owner::Main, Owner::Main)) {
            fragment = source
                .make_self_contained(&fragment, &Default::default())
                .map_err(litchi_docx::Error::from)?
                .into_owned();
        }
        plan.bytes += related_bytes(self, plan.graph.as_ref(), &[&receiver])?;
        let mut stories = Vec::new();
        let (after, raw) = Paste {
            step: *path
                .steps()
                .last()
                .ok_or_else(|| refusal("select a block to copy"))?,
            parent: &container,
            anchor,
            bytes: fragment,
            scope: matches!((&donor, &receiver), (Owner::Main, Owner::Main)).then_some(&source),
            budget: budget.saturating_sub(plan.bytes),
        }
        .apply(self, &snapshot, &receiver, &mut stories)?;
        self.edit_policy()?;
        let commit = self
            .publish_parts(
                (xml, after),
                usize::from(stories.is_empty()),
                false,
                stories,
                budget,
                (plan.graph, Some(&snapshot)),
            )?
            .with_related_bytes(plan.bytes);
        if let Some(ids) = plan.ids {
            let _ = commit.file().parts().copy_ids.set(ids);
        }
        let position = match ordinal {
            Some(p) => p,
            None if !matches!(receiver, Owner::Main) => added_position(parent, kind, raw)?,
            None => visible_child(self, commit.file(), parent, kind, raw)?,
        };
        let added = path_with(parent, Some((kind, position)));
        let commit = if node.props().is_empty() {
            commit
        } else {
            let target = (&added).into_target()?;
            let update = if command {
                commit
                    .file()
                    .set_command_with_limits(&target, node.props(), limits, None)?
            } else {
                commit
                    .file()
                    .set_with_limits(&target, node.props(), limits)?
            };
            commit.with_overrides(update)?
        };
        if let Some(id) = plan.control {
            Ids::published(commit.file(), id);
        }
        Ok((commit, added))
    }
}
