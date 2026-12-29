//! Independent note insertions and ordered appends to notes paragraphs.
use super::super::{Item, Kind, Nav, admit, owned_path};
use super::{Append, Change, Run, SemanticLimits};
use crate::{
    NewNode,
    path::{Path, PathArg},
};
use litchi_core::Position;
use litchi_odp::scene::Scope;

impl Run {
    pub(super) fn append_note(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
        index: usize,
    ) -> Option<Path<'static>> {
        let target = crate::path::resolve::get(&Nav::new(&self.base), parent).ok()?;
        let mut steps = target.steps().to_vec();
        let kind = if node.kind_name() == "notes" {
            Kind::Notes
        } else {
            Kind::Run
        };
        let values = admit(&self.base, None, kind, node.props(), limits).ok()?;
        let text = values.text.unwrap_or_default();
        let staged = self.staged.checked_add(text.len())?;
        if staged > limits.max_staged_bytes() || !litchi_core::xml::is_xml_text(&text) {
            return None;
        }
        match (target.item(), kind) {
            (Item::Slide(page), Kind::Notes) => {
                if text.is_empty()
                    || !values.format.is_empty()
                    || target.scene().page(*page)?.notes().is_some()
                    || !matches!(self.append, None | Some((_, Append::Notes)))
                    || self.index.pages.contains_key(page)
                {
                    return None;
                }
                self.index.pages.insert(*page, None);
                self.changes.push(Change::InsertNotes { page: *page, text });
                self.append = Some((*page, Append::Notes));
                steps.push(crate::node::PathStep::new("notes"));
            },
            (Item::Paragraph(story, paragraph), Kind::Run)
                if story.object.scope == Scope::Notes =>
            {
                let page = story.object.page;
                let para = target.scene().story(story)?.paragraphs().get(*paragraph)?;
                let first = para.runs().len();
                let next = match self.append {
                    None => first,
                    Some((on, Append::NoteRuns { paragraph: p, next }))
                        if (on, p) == (page, *paragraph) =>
                    {
                        next
                    },
                    Some((on, Append::NoteRuns { paragraph: p, .. }))
                        if (on, p) < (page, *paragraph) =>
                    {
                        first
                    },
                    _ => return None,
                };
                // A self-closing paragraph must expand before the next
                // append. The ordinary add path can also name any refusal.
                if target
                    .file()
                    .content_xml()
                    .ok()?
                    .get(para.range())?
                    .ends_with("/>")
                {
                    return None;
                }
                // Repeated insertions at the same end position retain order.
                // Only the second splice sees their final run indices.
                self.changes.push(Change::InsertRun {
                    story: story.clone(),
                    paragraph: *paragraph,
                    index: first,
                    text,
                });
                if !values.format.is_empty() {
                    self.changes.push(Change::SetTextProperties {
                        story: story.clone(),
                        paragraph: *paragraph,
                        run: Some(next),
                        properties: values.format,
                    });
                }
                self.append = Some((
                    page,
                    Append::NoteRuns {
                        paragraph: *paragraph,
                        next: next + 1,
                    },
                ));
                steps.push(crate::node::PathStep::at("run", Position::new(next)));
            },
            _ => return None,
        }
        self.first_index.get_or_insert(index);
        self.staged = staged;
        Some(owned_path(&steps))
    }
}
