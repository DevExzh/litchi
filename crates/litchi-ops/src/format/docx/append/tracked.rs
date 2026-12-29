//! Consecutive tracked body additions share the append buffer. Keep
//! each returned physical position, even when all paragraphs look alike.

use super::{Docx, Native, WorkEdit, body_edit, paragraph_path, simple_paragraph};
use crate::format::docx::{
    story,
    structure::tracked::{Insertion, Target, publish},
    write::Commit,
};
use crate::{BatchItem, NewNode, PathArg, Placement};
use litchi_core::{Position, selector::Path};
use litchi_docx::document::BodyAnchor;

impl Docx {
    pub(crate) fn tracked_appends<'a>(
        &self,
        items: &'a [BatchItem<'a>],
        budget: usize,
        parse: &mut dyn FnMut(&'a BatchItem<'a>) -> Option<(PathArg<'a>, NewNode<'a>)>,
    ) -> Option<(Commit, Vec<Path<'static>>)> {
        let first = story::body_paragraph(self, BodyAnchor::End).ok()?.get();
        let mut inserts = Vec::with_capacity(items.len());
        let mut paths = Vec::with_capacity(items.len());
        let mut tail = match body_edit(self, budget, true).ok()?? {
            WorkEdit::Eager(e) => Native::Eager(Box::new(e.append_paragraphs().ok()?)),
            WorkEdit::Source(e) => Native::Source(Box::new(e.append_paragraphs().ok()?)),
        };
        for item in items {
            let (_, node) = parse(item)?;
            if !matches!(node.placement(), None | Some(Placement::End)) {
                return None;
            }
            let request = Insertion::parse(node.props()).ok()??;
            let p = simple_paragraph(&request.props)?;
            let [run] = p.runs() else { return None };
            if run.text().contains(['\n', '\r', '\u{b}']) || *p.properties() != Default::default() {
                return None;
            }
            let at = match &mut tail {
                Native::Eager(e) => e.try_push(&p),
                Native::Source(e) => e.try_push(&p),
            }
            .ok()??;
            paths.push(paragraph_path(Position::new(first + inserts.len())));
            inserts.push((request.metadata?, Target::Paragraph(at, true)));
        }
        let work = match tail {
            Native::Eager(e) => WorkEdit::Eager(Box::new(e.finish().ok()?)),
            Native::Source(e) => WorkEdit::Source(Box::new(e.finish().ok()?)),
        };
        let commit = publish(self, work, budget, &inserts).ok()?;
        Some((commit, paths))
    }
}
