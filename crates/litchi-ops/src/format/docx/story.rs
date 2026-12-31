//! Paragraphs and runs of headers, footers, footnotes and endnotes:
//! `/header[N]/p[M]`, `/footer[N]/p[M]`, `/footnote[N]/p[M]`
//! and `/endnote[N]/p[M]`, with their runs.
//!
//! A story's paragraphs are read through the story's block index, as the
//! body's are, so every paragraph and run read applies. Writes reuse the
//! main document's element-path verbs: the leaf's `Edit::edit_story` runs
//! them on the story's content as a document body and splices the result
//! back into the part. Unscoped queries stay in the main story, and the
//! story nodes' views do not list their paragraphs.

use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_docx::BlockKind;
use litchi_docx::document::{
    BodyAnchor, BodyBlock, ElementAnchor, ElementPath, ElementStep, StoryTarget,
};

use super::element::{StoryKey, path_with, run_locations, story_path};
use super::node::{Node, Value};
use super::spec::Kind;
use super::write::{Commit, WorkEdit};
use super::{Docx, DocxEditor};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::placement::Placement;

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Docx)
}

/// The leaf target of a story key.
pub(super) fn target(key: &StoryKey) -> StoryTarget<'_> {
    match key {
        StoryKey::Part(name) => StoryTarget::Part(name),
        StoryKey::Note(kind, id) => StoryTarget::Note(*kind, *id),
    }
}

/// Whether `kind` is a story container a paragraph is added under.
const fn is_story(kind: Kind) -> bool {
    matches!(
        kind,
        Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote
    )
}

/// The story key of a story node itself (`/header[N]`, `/footnote[N]`).
pub(super) fn story_key(node: &Node<'_>) -> Result<StoryKey> {
    let step = node
        .address
        .steps()
        .last()
        .ok_or_else(|| error(Code::InternalError, "a story node has no address"))?;
    Ok(super::parts::story_of(node.docx, step.kind, step.ordinal as usize)?.0)
}

/// The path position of a block just added to `parent`, a story as it was
/// before. `direct` counts elements: a paragraph that holds a display equation
/// counts there, but is no `p` of a path.
pub(super) fn added_position(parent: &Node<'_>, kind: Kind, direct: Position) -> Result<Position> {
    let count = super::nav::container_of(parent)?.map_or(0, |blocks| {
        blocks
            .iter()
            .filter(|block| Kind::of_block(block.kind()) == Some(kind))
            .take_while(|block| block.direct_position().is_none_or(|at| at < direct))
            .count()
    });
    Ok(Position::new(count))
}

/// Count visible paragraphs up to the insertion point in the original body.
/// A wrapped paragraph counts in a path but has no direct position. Stop at
/// the actual anchor so a wrapper just after it stays after the new paragraph.
pub(super) fn body_paragraph(docx: &Docx, anchor: BodyAnchor) -> Result<Position> {
    let blocks = super::nav::load_body(docx)?;
    let (BodyAnchor::Before(target) | BodyAnchor::After(target)) = anchor else {
        return Ok(Position::new(blocks.count(BlockKind::Paragraph)));
    };
    let mut count = 0;
    for block in blocks.iter() {
        let here = block.direct_position().is_some_and(|at| match target {
            BodyBlock::Paragraph(p) => {
                at == p && matches!(block.kind(), BlockKind::Paragraph | BlockKind::Equation)
            },
            BodyBlock::Table(t) => at == t && block.kind() == BlockKind::Table,
            BodyBlock::ContentControl(c) => at == c && block.kind() == BlockKind::ContentControl,
            _ => false,
        });
        if here && matches!(anchor, BodyAnchor::Before(_)) {
            break;
        }
        count += usize::from(block.kind() == BlockKind::Paragraph);
        if here {
            break;
        }
    }
    Ok(Position::new(count))
}

impl Docx {
    fn story_edit(&self, editor: DocxEditor) -> Result<WorkEdit> {
        self.owner().check_source()?;
        WorkEdit::from(self.eager_editor(editor)?)
    }

    /// `add` of a paragraph or table under a story, or of a run under a story
    /// paragraph; `Err(editor)` hands the editor back for any other parent.
    pub(super) fn try_add_story(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<std::result::Result<(Commit, Path<'static>), DocxEditor>> {
        let kind = node.kind_name();
        let paragraph = kind.eq_ignore_ascii_case("p") || kind.eq_ignore_ascii_case("paragraph");
        let run = kind.eq_ignore_ascii_case("r") || kind.eq_ignore_ascii_case("run");
        if (paragraph || run)
            && super::structure::tracked::stories::secondary(parent)
            && let Some(request) = super::structure::tracked::Insertion::parse(node.props())?
            && let Some(meta) = request.metadata
        {
            return meta
                .add_story(self, editor, parent, node, &request.props, paragraph)
                .map(Ok)
                .map_err(|e| meta.refusal(e));
        }
        if paragraph && parent.element_kind() == Kind::TextBox {
            return self.add_box_paragraph(editor, parent, node).map(Ok);
        }
        let table = kind.eq_ignore_ascii_case("tbl") || kind.eq_ignore_ascii_case("table");
        if (paragraph || table) && is_story(parent.element_kind()) {
            let kind = if table { Kind::Table } else { Kind::Paragraph };
            return self.add_story_block(editor, parent, node, kind).map(Ok);
        }
        // Fields and bookmarks in a story paragraph take the mark route.
        if run
            && parent.element_kind() == Kind::Paragraph
            && let Some((key, path)) = story_path(parent)?
        {
            return self
                .add_story_run(editor, parent, &key, &path, node)
                .map(Ok);
        }
        if is_story(parent.element_kind()) && run {
            return Err(error(
                Code::UnsupportedCapability,
                "runs are added under a paragraph of the story",
            ));
        }
        Ok(Err(editor))
    }

    fn add_story_block(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        kind: Kind,
    ) -> Result<(Commit, Path<'static>)> {
        let key = story_key(parent)?;
        let paragraph = (kind == Kind::Paragraph)
            .then(|| {
                let covers_fill = self.covers_fill(node.props(), parent)?;
                super::structure::new_paragraph(node.props(), covers_fill)
            })
            .transpose()?;
        let anchor = self.story_anchor(parent, node.placement())?;
        let mut edit = self.story_edit(editor)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(error(
                Code::InternalError,
                "a story edit needs the package editor",
            ));
        };
        let position = eager.edit_story(target(&key), |story| -> Result<Position> {
            let body = ElementPath::body();
            if let Some(paragraph) = paragraph {
                return Ok(story.insert_paragraph_at(&body, anchor, &paragraph)?);
            }
            let mut layout = litchi_docx::properties::TablePropertyUpdate::default();
            let (table, borders) = super::nested::new_table(node.props(), &mut layout)?;
            let raw = story.insert_table_at(&body, anchor, &table)?;
            let path = body.child(ElementStep::Table(raw));
            if layout != Default::default() {
                super::write::apply_layout(
                    &layout,
                    node.props(),
                    false,
                    crate::registry::Operation::Add,
                    &mut |u| {
                        story
                            .set_table_properties_at(&path, u)
                            .map(|_| ())
                            .map_err(Error::from)
                    },
                )?;
            }
            if let Some(borders) = borders {
                let change: &mut dyn FnMut(&mut litchi_docx::properties::Table) =
                    &mut |t| t.borders = Some(borders);
                story.format_table_at(&path, change)?;
            }
            Ok(raw)
        })?;
        let commit = edit.commit(self)?;
        let position = added_position(parent, kind, position)?;
        Ok((commit, path_with(parent, Some((kind, position)))))
    }

    /// Where a new story paragraph goes among the story's blocks.
    pub(super) fn story_anchor(
        &self,
        parent: &Node<'_>,
        placement: Option<&Placement<'_>>,
    ) -> Result<ElementAnchor> {
        let blocks = super::nav::container_of(parent)?
            .ok_or_else(|| error(Code::InternalError, "a story holds no blocks"))?;
        let paragraph_at = |ordinal: usize| -> Result<Option<ElementStep>> {
            blocks
                .nth(BlockKind::Paragraph, Position::new(ordinal))
                .map(|block| {
                    block
                        .direct_position()
                        .map(ElementStep::Paragraph)
                        .ok_or_else(|| error(Code::InternalError, "a story block has no position"))
                })
                .transpose()
        };
        Ok(match placement {
            None | Some(Placement::End) => ElementAnchor::End,
            Some(Placement::Start) => ElementAnchor::Start,
            Some(Placement::Position(position)) => match paragraph_at(position.get())? {
                Some(step) => ElementAnchor::Before(step),
                None => ElementAnchor::End,
            },
            Some(Placement::Before(path) | Placement::After(path)) => {
                let sibling = crate::path::resolve::get(&super::Nav::new(self), path)?;
                let same_story = sibling.element_kind() == Kind::Paragraph
                    && sibling.address.steps().len() == parent.address.steps().len() + 1
                    && sibling.address.steps().starts_with(parent.address.steps());
                if !same_story {
                    return Err(error(
                        Code::InvalidArgument,
                        "a story paragraph goes beside a paragraph of the same story",
                    ));
                }
                let ordinal = sibling
                    .address
                    .steps()
                    .last()
                    .map_or(0, |step| step.ordinal as usize);
                let step = paragraph_at(ordinal)?
                    .ok_or_else(|| error(Code::PathNotFound, "the sibling paragraph is gone"))?;
                if matches!(placement, Some(Placement::Before(_))) {
                    ElementAnchor::Before(step)
                } else {
                    ElementAnchor::After(step)
                }
            },
            Some(_) => {
                return Err(error(
                    Code::UnsupportedCapability,
                    "a story paragraph is placed at the start, the end, a position or beside a sibling",
                ));
            },
        })
    }

    fn add_story_run(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        key: &StoryKey,
        path: &ElementPath,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let run = super::structure::new_run(node.props(), self.covers_fill(node.props(), parent)?)?;
        let (at, ordinal) = self.story_run_anchor(parent, node)?;
        let mut edit = self.story_edit(editor)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(error(
                Code::InternalError,
                "a story edit needs the package editor",
            ));
        };
        eager.edit_story(target(key), |story| -> Result<Position> {
            Ok(story.insert_run_at(path, at, &run)?)
        })?;
        let commit = edit.commit(self)?;
        Ok((
            commit,
            path_with(parent, Some((Kind::Run, Position::new(ordinal)))),
        ))
    }

    pub(super) fn story_run_anchor(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<(Option<Position>, usize)> {
        let Value::Paragraph { paragraph, .. } = &parent.value else {
            return Err(error(
                Code::InternalError,
                "a paragraph node holds no paragraph",
            ));
        };

        let locations = run_locations(self, paragraph)?;
        let index = super::nested::sibling_position(
            self,
            parent,
            Kind::Run,
            locations.len(),
            node.placement(),
        )?;
        let (at, ordinal) = match index {
            None => (None, locations.len()),
            Some(index) if index >= locations.len() => (None, locations.len()),
            Some(index) => match locations.get(index).map(Vec::as_slice) {
                Some([ElementStep::Run(run)]) => (Some(*run), index),
                _ => {
                    return Err(error(
                        Code::UnsupportedCapability,
                        "a run goes beside a direct run of the paragraph",
                    ));
                },
            },
        };
        Ok((at, ordinal))
    }

    /// `remove` of story paragraphs and runs; `Err(editor)` when no target
    /// is in a story. A story keeps at least one paragraph.
    pub(super) fn try_remove_story(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
    ) -> Result<std::result::Result<Commit, DocxEditor>> {
        let mut found = Vec::with_capacity(nodes.len());
        for node in nodes {
            if let Some(story) = story_path(node)? {
                found.push((story, node));
            }
        }
        if found.is_empty() {
            return Ok(Err(editor));
        }
        if found.len() != nodes.len() {
            return Err(error(
                Code::UnsupportedCapability,
                "one remove takes story elements or main-story elements, not both",
            ));
        }
        if found
            .iter()
            .any(|(_, node)| !matches!(node.element_kind(), Kind::Paragraph | Kind::Run))
        {
            return Err(error(
                Code::UnsupportedCapability,
                "story paragraphs and runs are removed; other story elements are not",
            ));
        }
        // A story's last paragraph stays: a header, footer or note needs one.
        for (key, _) in found.iter().map(|((key, _), node)| (key, node)) {
            let paragraphs = found
                .iter()
                .filter(|((other, _), node)| other == key && node.element_kind() == Kind::Paragraph)
                .count();
            let parent = found
                .iter()
                .find(|((other, _), _)| other == key)
                .map(|(_, node)| *node)
                .ok_or_else(|| error(Code::InternalError, "a story target vanished"))?;
            let total = super::parts::story_blocks(self, story_value(parent)?)?
                .map_or(0, |blocks| blocks.count(BlockKind::Paragraph));
            if paragraphs > 0 && paragraphs >= total {
                return Err(error(
                    Code::InvalidArgument,
                    "a header, footer or note keeps at least one paragraph",
                ));
            }
        }
        let mut edit = self.story_edit(editor)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(error(
                Code::InternalError,
                "a story edit needs the package editor",
            ));
        };
        let mut index = 0;
        while index < found.len() {
            let key = found[index].0.0.clone();
            let end = index
                + found[index..]
                    .iter()
                    .take_while(|((other, _), _)| *other == key)
                    .count();
            let mut paths: Vec<&ElementPath> = found[index..end]
                .iter()
                .map(|((_, path), _)| path)
                .collect();
            // Later positions first, so no removal shifts another.
            paths.sort_by(|left, right| {
                super::nested::order_key(right).cmp(&super::nested::order_key(left))
            });
            eager.edit_story(target(&key), |story| -> Result<()> {
                for path in paths {
                    story.remove_element_at(path)?;
                }
                Ok(())
            })?;
            index = end;
        }
        Ok(Ok(edit.commit(self)?))
    }
}

/// The part value of the story a story element belongs to.
fn story_value(node: &Node<'_>) -> Result<super::parts::PartValue> {
    let steps = node.address.steps();
    let skip = usize::from(
        steps
            .first()
            .is_some_and(|step| matches!(step.kind, Kind::Footnotes | Kind::Endnotes)),
    );
    let step = steps
        .get(skip)
        .ok_or_else(|| error(Code::InternalError, "a story element has no story step"))?;
    Ok(super::parts::story_of(node.docx, step.kind, step.ordinal as usize)?.1)
}
