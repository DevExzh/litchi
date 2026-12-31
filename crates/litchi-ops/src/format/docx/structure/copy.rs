//! Same-document copies keep the source markup and shared styles. Only
//! identities owned by a copied element are rewritten.
mod identity;
mod notes;
pub(in crate::format::docx) use identity::Reserved;

use super::super::{
    Docx, DocxEditor, Kind, Node,
    control::Ids,
    element::{path_with, run_locations, structural_path},
    main_part::splice,
    nav::Nav,
    nested::{block_anchor, parent_node, sibling_position, visible_child},
    node::Value,
    write::Commit,
};
use super::transfer::refusal;
use super::{fragments::compatible_scopes, resolve_path};
use crate::{IntoTarget as _, NewNode, PathArg, Result, transaction::SemanticLimits};
use litchi_core::{Position, selector::Path};
use litchi_docx::document::{ElementAnchor, ElementPath, ElementStep};
use litchi_ooxml_common::mce::InScopeNamespaces;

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
            structural_path(&original)?
        };
        if matches!(kind, Kind::Paragraph | Kind::Table | Kind::Sdt) && parent.kind != Kind::Body {
            return Err(refusal(
                "copy this block to the document body or use Word for another destination",
            ));
        }
        let container = if parent.kind == Kind::Body {
            ElementPath::body()
        } else {
            structural_path(parent)?
        };
        let (anchor, ordinal) = match (kind, &parent.value) {
            (Kind::Paragraph | Kind::Table | Kind::Sdt, _) if parent.kind == Kind::Body => {
                if kind == Kind::Sdt && matches!(path.steps(), [.., ElementStep::Paragraph(_), _]) {
                    return Err(refusal(
                        "choose a block content control to copy into the body",
                    ));
                }
                (
                    block_anchor(self, parent, &container, node.placement(), None)?,
                    None,
                )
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
                    "copy a paragraph, table or block control to the body, a run, link or object to a paragraph or a row within its table",
                ));
            },
        };
        let xml = snapshot.shared_xml()?;
        let mut plan = identity::Copy::default();
        let (span, at, raw, [left, right]) = snapshot.copy_slot(&path, &container, anchor)?;
        let scope = |at| {
            InScopeNamespaces::at_offset(&xml, at, &Default::default())
                .map_err(litchi_docx::Error::from)
        };
        let source = scope(span.start)?;
        if !compatible_scopes(&source, &scope(at)?, &xml[span.clone()], &[]) {
            return Err(refusal(
                "choose a copy destination with the same namespace bindings",
            ));
        }
        let mut fragment = plan.duplicate(
            self,
            &xml,
            &xml[span],
            &source,
            snapshot.word_namespace(),
            kind,
        )?;
        // Word joins consecutive tables into one on open.
        if left || right {
            let separator = format!(r#"<w:p xmlns:w="{}"/>"#, snapshot.word_namespace());
            if left {
                fragment.splice(0..0, separator.bytes());
            }
            if right {
                fragment.extend_from_slice(separator.as_bytes());
            }
        }
        if let Some(graph) = &plan.graph {
            let original = self.property_package()?;
            let before = original.opc_package();
            let after = graph.package();
            for part in after
                .iter_parts()
                .filter(|p| !before.contains_part(p.partname()))
            {
                plan.bytes += part.payload_len()? + part.rels().to_xml().len();
            }
            plan.bytes += before.main_document_part()?.rels().to_xml().len()
                + after.main_document_part()?.rels().to_xml().len();
        }
        let after = splice(
            &xml,
            vec![(at..at, fragment)],
            budget.saturating_sub(plan.bytes),
        )?;
        self.edit_policy()?;
        let commit = self
            .publish_parts(
                (xml, after),
                1,
                false,
                Vec::new(),
                budget,
                (plan.graph, Some(&snapshot)),
            )?
            .with_related_bytes(plan.bytes);
        if let Some(ids) = plan.ids {
            let _ = commit.file().parts().copy_ids.set(ids);
        }
        let position = match ordinal {
            Some(p) => p,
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
