//! `add` and `set` of the breaks of a paragraph.

use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_docx::RunBreakType;
use litchi_docx::document::{ElementPath, ElementStep};

use super::super::{BREAK_REGISTRY, MarkValue, breaks};
use super::{error, paragraph_node};
use crate::error::{Code, Error, Result};
use crate::format::docx::element::{
    StoryKey, element_path, path_with, refusal, run_locations, story_path,
};
use crate::format::docx::node::{Node, Value};
use crate::format::docx::spec::Kind;
use crate::format::docx::write::{Commit, WorkEdit};
use crate::format::docx::{Docx, DocxEditor, nested, story};
use crate::new_node::NewNode;
use crate::props::Props;
use crate::registry::Operation;
use crate::value::Scalar;

/// The break type `props` name, if any.
fn break_type(props: &Props<'_>, operation: Operation) -> Result<Option<RunBreakType>> {
    let mut kind = None;
    for (key, value) in props.iter() {
        let named = |error: Error| {
            error
                .with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Docx)
        };
        let (_, entry) = BREAK_REGISTRY.resolve(key.as_str()).map_err(named)?;
        entry
            .prepare(operation, value, |_, value| {
                let next = match value {
                    Some(Scalar::Token("column")) => RunBreakType::Column,
                    Some(Scalar::Token("textWrapping" | "line")) => RunBreakType::TextWrapping,
                    _ => RunBreakType::Page,
                };
                if kind.replace(next).is_some_and(|previous| previous != next) {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "`type` and `breakType` name different break types",
                    ));
                }
                Ok(())
            })
            .map_err(named)?;
    }
    Ok(kind)
}

impl Docx {
    /// `add` of a break as a run of its own.
    pub(super) fn add_break(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let path = element_path(parent)?;
        let kind = break_type(node.props(), Operation::Add)?.unwrap_or(RunBreakType::Page);
        let Value::Paragraph { paragraph, .. } = &parent.value else {
            return Err(refusal("the break parent holds no paragraph"));
        };
        let locations = run_locations(self, paragraph)?;
        let at =
            nested::sibling_position(self, parent, Kind::Run, locations.len(), node.placement())?;
        let direct = match at {
            None => None,
            Some(index) if index >= locations.len() => None,
            Some(index) => match locations.get(index).map(Vec::as_slice) {
                Some([ElementStep::Run(run)]) => Some(*run),
                _ => {
                    return Err(refusal("a break goes beside a direct run of the paragraph"));
                },
            },
        };
        // The new break's ordinal: the breaks of the runs before it.
        let before = breaks(&parent.value)?
            .iter()
            .filter(|(_, run)| at.is_none_or(|at| *run < at))
            .count();
        self.owner().check_source()?;
        let mut edit = WorkEdit::from(editor)?;
        match &mut edit {
            WorkEdit::Eager(edit) => edit.insert_break_at(&path, direct, kind),
            WorkEdit::Source(edit) => edit.insert_break_at(&path, direct, kind),
        }
        .map_err(Error::from)?;
        let commit = edit.commit(self)?;
        Ok((
            commit,
            path_with(parent, Some((Kind::Break, Position::new(before)))),
        ))
    }

    /// `set` of breaks: their type.
    pub(super) fn set_breaks(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
    ) -> Result<Commit> {
        let kind = break_type(props, Operation::Set)?;
        let mut targets = Vec::with_capacity(nodes.len());
        for node in nodes {
            let gone = || error(Code::PathNotFound, "the break's run is gone");
            let Value::Mark(mark) = &node.value else {
                return Err(error(Code::InternalError, "a mark node holds no mark"));
            };
            let MarkValue::Break { anchor, run, .. } = mark.as_ref() else {
                return Err(error(Code::InternalError, "a break node holds no break"));
            };
            let Value::Paragraph { paragraph, .. } = &anchor.paragraph else {
                return Err(error(
                    Code::InternalError,
                    "a break node holds no paragraph",
                ));
            };
            let ordinal = node.address.steps().last().ok_or_else(gone)?.ordinal as usize;
            let within = breaks(&anchor.paragraph)?
                .iter()
                .take(ordinal)
                .filter(|(_, other)| other == run)
                .count();
            let owner = paragraph_node(self, &anchor.paragraph, &anchor.address);
            let (key, mut path) = match story_path(&owner)? {
                Some((key, path)) => (Some(key), path),
                None => (None, element_path(&owner)?),
            };
            let location = run_locations(self, paragraph)?;
            for step in location.get(*run).ok_or_else(gone)? {
                path = path.child(*step);
            }
            targets.push((key, path, Position::new(within)));
        }
        self.owner().check_source()?;
        let mut edit = if targets.iter().any(|(key, ..)| key.is_some()) {
            WorkEdit::from(self.eager_editor(editor)?)?
        } else {
            WorkEdit::from(editor)?
        };
        if let Some(kind) = kind {
            for (key, path, ordinal) in &targets {
                set_break(&mut edit, key.as_ref(), path, *ordinal, kind)?;
            }
        }
        edit.commit(self)
    }
}

fn set_break(
    edit: &mut WorkEdit,
    key: Option<&StoryKey>,
    run: &ElementPath,
    ordinal: Position,
    kind: RunBreakType,
) -> Result<()> {
    match (key, edit) {
        (None, WorkEdit::Eager(edit)) => edit.set_break_type_at(run, ordinal, kind),
        (None, WorkEdit::Source(edit)) => edit.set_break_type_at(run, ordinal, kind),
        (Some(key), WorkEdit::Eager(edit)) => edit.edit_story(story::target(key), |tree| {
            tree.set_break_type_at(run, ordinal, kind)
        }),
        (Some(_), WorkEdit::Source(_)) => {
            return Err(refusal("this story needs the owning package editor"));
        },
    }
    .map_err(Error::from)?;
    Ok(())
}
