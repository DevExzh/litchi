//! Manual page, column and line breaks.

use super::super::edit::{story_text, unsupported_property};
use super::super::spec::{self, Kind};
use super::super::{Doc, Nav, Node, WriteCommit, marks};
use super::{limit, token};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::ValueType;
use litchi_core::FileFormat;
use litchi_core::selector::Path;
use litchi_doc::body_text::BreakKind;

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
        let mut kind = BreakKind::Page;
        let mut key = None;
        for (name, value) in node.props().iter() {
            let name = name.as_str();
            if key.is_some() || !name.eq_ignore_ascii_case("type") {
                return Err(unsupported_property(
                    name,
                    "a DOC break takes only its type",
                ));
            }
            key = Some(name);
            kind = match token(value, ValueType::Token(&spec::BREAK_TYPE), name)? {
                "column" => BreakKind::Column,
                "textWrapping" | "line" => BreakKind::Line,
                _ => BreakKind::Page,
            };
        }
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
            match key {
                Some(key) => story_text::named(error, key),
                None => error,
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
