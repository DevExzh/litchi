//! Use the scanner's source ranges for direct splices and for linked
//! text that needs to move under a formatting span.
use super::{Fragment, Result, RunKind, StoryRef, encode, missing, unsupported};
use std::ops::Range;

impl super::Planner<'_> {
    pub(in crate::scene::change) fn set_piece(
        &mut self,
        story: &StoryRef,
        paragraph: usize,
        run: usize,
        index: usize,
        text: &str,
    ) -> Result<()> {
        let para = self.paragraph(story, paragraph)?;
        let run = para.runs.get(run).ok_or_else(|| missing("run"))?;
        if run.kind == RunKind::Field {
            return Err(unsupported("ODP field runs are computed and cannot be set"));
        }
        let range = self
            .scene
            .sources(run)
            .get(index)
            .ok_or_else(|| missing("text piece"))?
            .source
            .clone();
        let tag = if run.kind == RunKind::Text {
            &para.start_tag
        } else {
            &run.start_tag
        };
        let value = encode(self.inline_prefix(tag)?, text)?;
        let fragment = if value.markup.is_empty() {
            Fragment::Delete
        } else if value.plain {
            Fragment::Text(value.markup)
        } else {
            Fragment::Markup(value.markup)
        };
        self.link_edit(run)?.pieces.push((range, fragment));
        Ok(())
    }
}

pub(in crate::scene::change) fn rewrite(
    body: &str,
    xml: &str,
    mut edits: Vec<(Range<usize>, Fragment)>,
) -> Result<String> {
    let base = body.as_ptr() as usize - xml.as_ptr() as usize;
    let mut cursor = base;
    for (range, _) in &mut edits {
        if range.start < cursor || range.end > base + body.len() {
            return Err(super::super::invalid("overlapping ODP inline edits"));
        }
        cursor = range.end;
        *range = range.start - base..range.end - base;
    }
    super::super::Plan { edits }.assemble(body, &mut Default::default())
}
