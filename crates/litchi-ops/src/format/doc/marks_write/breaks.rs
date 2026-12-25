//! Manual page, column and line breaks.

use super::super::edit::{story_text, unsupported_property};
use super::super::node::Item;
use super::super::spec::{self, Kind};
use super::super::{Doc, Nav, Node, WriteCommit, marks};
use super::{limit, token};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::ValueType;
use litchi_core::FileFormat;
use litchi_core::selector::Path;
use litchi_doc::body_text::BreakKind;

/// The kind that `props` name, with the key as the caller spelled it.
fn break_kind<'p>(props: &'p Props<'_>, adding: bool) -> Result<Option<(BreakKind, &'p str)>> {
    let mut kind: Option<(BreakKind, &str)> = None;
    for (name, value) in props.iter() {
        let name = name.as_str();
        let known =
            name.eq_ignore_ascii_case("breakType") || adding && name.eq_ignore_ascii_case("type");
        if !known {
            return Err(unsupported_property(
                name,
                "a DOC break takes only its type, and `breakType` changes it",
            ));
        }
        let next = match token(value, ValueType::Token(&spec::BREAK_TYPE), name)? {
            "column" => BreakKind::Column,
            "textWrapping" | "line" => BreakKind::Line,
            _ => BreakKind::Page,
        };
        if kind
            .replace((next, name))
            .is_some_and(|(previous, _)| previous != next)
        {
            return Err(Error::new(
                Code::InvalidValue,
                "`type` and `breakType` name different break types",
            )
            .with_property_wire(name.to_owned())
            .with_format(FileFormat::Doc));
        }
    }
    Ok(kind)
}

/// `set` of the type of a break.
pub(super) fn set(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let Item::Break(mark, at) = node.item() else {
        return Err(Error::new(Code::InternalError, "expected a DOC break"));
    };
    let kind = break_kind(props, false)?;
    let mut edit = node.doc.native_edit(limits)?;
    if let Some((kind, key)) = kind
        && kind.character() != *mark
    {
        edit.set_break(*at, kind)
            .map_err(|error| story_text::named(error.into(), key))?;
    }
    node.doc.publish(edit, props.len(), limits)
}

impl Doc {
    /// `add` of a break under a paragraph of any story. The path is that of
    /// the break among those of its paragraph.
    pub(super) fn add_break(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        if !["break", "br", "pagebreak"]
            .iter()
            .any(|name| node.kind_name().eq_ignore_ascii_case(name))
        {
            return Ok(None);
        }
        let (kind, key) = break_kind(node.props(), true)?.unwrap_or((BreakKind::Page, ""));
        if parent.element_kind() != Kind::Paragraph {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "a break is added under a paragraph",
            )
            .with_format(FileFormat::Doc));
        }
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        let at = story_text::run_place(self, parent, node.placement())?;
        let mut edit = self.native_edit(limits)?;
        edit.insert_break(at, kind).map_err(|error| {
            let error = Error::from(error);
            if key.is_empty() {
                error
            } else {
                story_text::named(error, key)
            }
        })?;
        let commit = self.publish(edit, 1, limits)?;
        let path = Path::from_steps(
            parent
                .path()
                .steps()
                .iter()
                .map(|step| step.to_step().into_owned()),
        );
        let path = PathArg::from(path);
        let saved = crate::path::resolve::get(&Nav::new(&commit.after), &path)?;
        let index = match saved.native_paragraph()? {
            Some(paragraph) => marks::breaks(&commit.after, paragraph)?
                .iter()
                .position(|&(_, found)| found == at),
            None => None,
        }
        .ok_or_else(|| Error::new(Code::InternalError, "the new DOC break is missing"))?;
        Ok(Some((
            commit,
            story_text::child_path(parent, "break", index),
        )))
    }
}
