//! Same-document copies keep the source markup and shared styles. Only
//! identities owned by a copied element are rewritten.
mod identity;

use super::super::{
    Docx, DocxEditor, Kind, Node,
    control::Ids,
    element::{path_with, refusal, run_locations, structural_path},
    main_part::splice,
    nav::Nav,
    nested::{block_anchor, sibling_position, visible_child},
    node::Value,
    write::Commit,
};
use super::{fragments::compatible_scopes, resolve_path};
use crate::{IntoTarget as _, NewNode, PathArg, Result, transaction::SemanticLimits};
use litchi_core::{Position, selector::Path};
use litchi_docx::document::{ElementAnchor, ElementPath, ElementStep};
use litchi_ooxml_common::mce::InScopeNamespaces;

impl Docx {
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
        if matches!(kind, Kind::Picture | Kind::Chart) {
            return Err(refusal("copy drawings and their related parts in Word"));
        }
        let path = structural_path(&original)?;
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
                    "copy a paragraph, table or block control to the body, a run to a paragraph or a row within its table",
                ));
            },
        };
        let mut raw = Position::new(0);
        let mut control = None;
        let commit = self.change_main(editor, budget, 1, |xml, _, snapshot, _| {
            let (span, at, inserted, [left, right]) =
                snapshot.copy_slot(&path, &container, anchor)?;
            raw = inserted;
            let scope = |offset| {
                InScopeNamespaces::at_offset(xml, offset, &Default::default())
                    .map_err(litchi_docx::Error::from)
            };
            if !compatible_scopes(&scope(span.start)?, &scope(at)?, &xml[span.clone()], &[]) {
                return Err(refusal(
                    "choose a copy destination with the same namespace bindings",
                ));
            }
            let mut fragment =
                self.duplicate(xml, span, snapshot.word_namespace(), kind, &mut control)?;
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
            splice(xml, vec![(at..at, fragment)], budget)
        })?;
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
        if let Some(id) = control {
            Ids::published(commit.file(), id);
        }
        Ok((commit, added))
    }
}
