//! New footnotes and endnotes, and the text and layout of a note.

use super::super::marks_write;
use super::super::node::{Item, Story};
use super::super::spec::{self, Kind};
use super::run::unsupported;
use super::{Assignment, Doc, Node, Result, WriteCommit, limit, story, story_text};
use crate::new_node::NewNode;
use crate::placement::Placement;
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, Error};
use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_doc::CpRange;
use litchi_doc::body_text::StoryParagraph;

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Doc)
}

impl Doc {
    /// `add` of a footnote or endnote, whose reference goes at the end of a
    /// body paragraph, before a run of it, or after a run.
    pub(in crate::format::doc) fn add_note(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        let endnote = node.kind_name().eq_ignore_ascii_case("endnote");
        if !endnote && !node.kind_name().eq_ignore_ascii_case("footnote") {
            return Ok(None);
        }
        let props = node.props();
        if let Some((key, _)) = props.iter().find(|(key, _)| {
            !spec::NOTE_PROPS
                .iter()
                .any(|spec| spec.access.add && key.eq_ignore_ascii_case(spec.name))
        }) {
            return Err(unsupported(
                key.as_str(),
                "DOC notes do not take this property when they are added",
            ));
        }
        let mut assignment = Assignment::parse(props, false)?;
        assignment.paragraph_overrides();
        let Some(text) = assignment.text.take() else {
            return Err(error(Code::MissingProperty, "a new note needs its text")
                .with_property_wire("text"));
        };
        let at = match parent.element_kind() {
            Kind::Paragraph if !story_text::holds(parent) => {
                story_text::run_place(self, parent, node.placement())?
            },
            Kind::Run if !story_text::holds(parent) => {
                if !matches!(node.placement(), None | Some(Placement::End)) {
                    return Err(error(
                        Code::UnsupportedCapability,
                        "a note under a run goes right after the run",
                    ));
                }
                parent
                    .run()
                    .and_then(litchi_doc::Run::cp_range)
                    .ok_or_else(|| error(Code::UnsupportedCapability, "the DOC run has no text"))?
                    .end()
            },
            _ => {
                return Err(error(
                    Code::UnsupportedCapability,
                    "footnotes and endnotes are added under a body paragraph or its runs",
                ));
            },
        };
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        limit(
            LimitKind::StagedBytes,
            text.len(),
            limits.max_staged_bytes(),
        )?;
        let mut requested: Vec<_> = assignment
            .formats
            .into_iter()
            .map(|format| ("", format))
            .collect();
        story::note_defaults(&mut requested);
        let formats: Vec<_> = requested.into_iter().map(|(_, format)| format).collect();
        let characters: Vec<_> = formats.iter().map(|format| format.value(false)).collect();
        let mut content = StoryParagraph::default();
        content.text = &text;
        content.characters = &characters;
        content.layout = &assignment.layout;
        let mut edit = self.native_edit(limits)?;
        story_text::fonts(&mut edit, &formats)?;
        let key = props.iter().next().map_or("text", |(key, _)| key.as_str());
        let index = edit
            .insert_note(at, endnote, &content)
            .map_err(|e| story_text::placed(e, key))?;
        let commit = self.publish(edit, 1, limits)?;
        let name = if endnote { "endnote" } else { "footnote" };
        Ok(Some((commit, marks_write::top_path(name, index))))
    }
}

/// Whether [`stage`] sets `key` of a note.
pub(super) fn sets(key: &str) -> bool {
    ["text", "align", "direction"]
        .iter()
        .any(|name| key.eq_ignore_ascii_case(name))
}

/// Stage the text, the alignment and the direction of a note.
pub(super) fn stage(
    edit: &mut crate::format::doc::edit::slot::BodyEdit,
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    let Item::Story { story, .. } = node.item() else {
        return Err(error(Code::InternalError, "a DOC note has no text"));
    };
    let mut assignment = Assignment::parse(props, false)?;
    assignment.paragraph_overrides();
    let paragraphs = story.paragraphs();
    // The last paragraphs first, whose places the text does not move.
    for paragraph in paragraphs.iter().rev() {
        story_text::layout(edit, paragraph, &assignment, None, props)?;
    }
    let Some(text) = &assignment.text else {
        return Ok(());
    };
    limit(
        LimitKind::StagedBytes,
        text.len(),
        limits.max_staged_bytes(),
    )?;
    if node.text()?.as_deref() == Some(text.as_str()) {
        return Ok(());
    }
    let (Some(first), true) = (
        paragraphs.first(),
        paragraphs[1..]
            .iter()
            .all(|p| p.text().is_ok_and(str::is_empty)),
    ) else {
        return Err(unsupported(
            "text",
            "the DOC note has text in several paragraphs; set the text of one of them",
        ));
    };
    let marks = first.text()?.chars().take_while(|&c| c == '\u{2}').count() as u32;
    let content = first
        .content_cp_range()
        .and_then(|range| CpRange::new(range.start() + marks, range.end()))
        .ok_or_else(|| unsupported("text", "the DOC note has no text"))?;
    edit.replace_story_text(content, text)
        .map_err(|e| story_text::named(e.into(), "text"))
}

pub(in crate::format::doc) fn remove(
    node: &Node<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let Item::Story { story, .. } = node.item() else {
        return Err(error(Code::InternalError, "a DOC note has no text"));
    };
    debug_assert!(matches!(story.as_ref(), Story::Note(_)));
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = node.doc.native_edit(limits)?;
    edit.remove_note(
        node.own_position().unwrap_or(Position::new(0)),
        node.element_kind() == Kind::Endnote,
    )?;
    node.doc.publish(edit, 1, limits)
}
