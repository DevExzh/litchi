//! Apply edits using the very same source ranges that contributed text
//! during scanning. No offsets are inferred from decoded string lengths.
use super::{Fragment, Result, Run, encode};
use crate::scene::scan::Piece;
use std::ops::Range;

fn range(parts: &[Piece], index: usize, xml: &str) -> Result<Range<usize>> {
    let mut range = parts
        .get(index)
        .ok_or_else(|| super::super::missing("text piece"))?
        .source
        .clone();
    // A producer may spell an empty whitespace control with a closing tag.
    let raw = &xml[range.clone()];
    if raw.starts_with('<')
        && !raw.starts_with("<!")
        && !raw.ends_with("/>")
        && xml[range.end..].starts_with("</")
    {
        range.end += xml[range.end..]
            .find('>')
            .ok_or_else(|| super::super::invalid("missing control end tag"))?
            + 1;
    }
    Ok(range)
}

impl super::Planner<'_> {
    pub(super) fn replace_pieces(
        &mut self,
        run: &Run,
        prefix: &str,
        edits: &[(usize, &str)],
    ) -> Result<()> {
        let parts = self.scene.sources(run);
        for &(index, text) in edits {
            let at = range(parts, index, self.xml)?;
            let encoded = encode(prefix, text)?;
            let fragment = if encoded.markup.is_empty() {
                Fragment::Delete
            } else if encoded.plain {
                Fragment::Text(encoded.markup)
            } else {
                Fragment::Markup(encoded.markup)
            };
            self.push(at, fragment);
        }
        Ok(())
    }

    pub(super) fn rewrite_pieces(
        &self,
        run: &Run,
        body: &str,
        prefix: &str,
        edits: &[(usize, &str)],
    ) -> Result<String> {
        let parts = self.scene.sources(run);
        let mut out = String::new();
        let mut cursor = body.as_ptr() as usize - self.xml.as_ptr() as usize;
        let end = cursor + body.len();
        for &(index, text) in edits {
            let at = range(parts, index, self.xml)?;
            if at.start < cursor || at.end > end {
                return Err(super::super::invalid("overlapping ODP link edits"));
            }
            out.push_str(&self.xml[cursor..at.start]);
            out.push_str(&encode(prefix, text)?.markup);
            cursor = at.end;
        }
        out.push_str(&self.xml[cursor..end]);
        Ok(out)
    }
}
