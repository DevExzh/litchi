//! Paragraph and run placement within a text story.
mod lists;

use super::{
    Fragment, Planner, Range, Result, StartTag, StoryRef, encode, invalid, missing,
    paragraph_qname, template, unsupported,
};
use crate::{
    attributes::{Bindings, Cursor},
    scene::{Paragraph, RunKind},
};
use quick_xml::{Reader, events::Event};

/// A paragraph in a story, or a run in one of its paragraphs.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextPosition {
    /// The containing text frame or table cell.
    pub story: StoryRef,
    /// For runs, the zero-based paragraph containing the run.
    pub paragraph: Option<usize>,
    /// Zero-based paragraph or run position.
    pub index: usize,
}

/// How to place an existing paragraph or run.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum TextAction {
    /// Move to a final position.
    Move,
    /// Move before another paragraph, retaining the source list level.
    MoveBefore,
    /// Exchange the two elements.
    Swap,
    /// Insert a copy with the source list level.
    Copy,
    /// Insert a copy before another paragraph.
    CopyBefore,
}

impl Paragraph {
    /// Whether replacing all text would discard fields, links or other inline objects.
    #[must_use]
    pub fn has_inline_objects(&self) -> bool {
        !self.objects.is_empty()
    }
}

impl<'a> Planner<'a> {
    /// When a single span, link or field leaves its paragraph, the two
    /// literal neighbours must remain independently addressable.
    pub(super) fn separate_runs(
        &mut self,
        story: &StoryRef,
        paragraph: usize,
        run: usize,
    ) -> Result<()> {
        let p = self.paragraph(story, paragraph)?;
        if run > 0
            && run < p.runs.len().saturating_sub(1)
            && p.runs[run - 1].kind == RunKind::Text
            && p.runs[run + 1].kind == RunKind::Text
        {
            let left = p.runs[run - 1].range();
            let prefix = self.inline_prefix(&p.start_tag)?;
            let markup = format!("<{prefix}:span>{}</{prefix}:span>", &self.xml[left.clone()]);
            self.push(left, Fragment::Markup(markup));
        }
        Ok(())
    }

    // If a removed item started a numbered sequence, the next item in
    // that list inherits the restart unless it already has its own.
    pub(super) fn keep_restart(
        &mut self,
        owner: &StoryRef,
        index: usize,
        removed: &std::collections::HashSet<usize>,
    ) -> Result<()> {
        let p = self.paragraph(owner, index)?;
        if p.item.as_ref() != Some(&p.removal) {
            return Ok(());
        }
        let Some((item, parents)) = p.wrappers.split_last() else {
            return Ok(());
        };
        let old = &self.xml[item.start_tag.clone()];
        let Some((_, value)) = crate::scene::parts::raw_attributes(&old.as_bytes()[1..])
            .find(|(k, _)| k.ends_with(b":start-value"))
        else {
            return Ok(());
        };
        for next in &self.story(owner)?.paragraphs[index + 1..] {
            let Some((other, enclosing)) = next.wrappers.split_last() else {
                break;
            };
            if parents != enclosing
                || !other.item
                || self.xml[other.start_tag.clone()].contains(":start-value")
            {
                break;
            }
            if removed.contains(&next.removal.start) {
                continue;
            }
            self.tag(
                &other.start_tag,
                format!("{}:start-value", self.inline_prefix(&other.start_tag)?),
                Some(crate::scene::parts::unescape(value)),
            );
            break;
        }
        Ok(())
    }

    pub(super) fn insert_paragraph(
        &mut self,
        reference: &StoryRef,
        index: usize,
        before: bool,
        text: &str,
        copy: Option<String>,
    ) -> Result<()> {
        let story = self.story(reference)?;
        let prefix = self.text_prefix()?;
        if index > story.paragraphs.len() {
            return Err(invalid("the ODP paragraph position is outside the story"));
        }
        let next = story.paragraphs.get(index);
        let previous = index.checked_sub(1).and_then(|i| story.paragraphs.get(i));
        let after = previous.is_some() && (!before || next.is_none());
        let neighbour = if after { previous } else { next };
        let mut markup = if let Some(copy) = copy {
            copy
        } else {
            let content = encode(prefix, text)?.markup;
            if let Some(p) = neighbour {
                let tag = &self.xml[p.start_tag.clone()];
                format!("{}{content}</{}>", template(tag)?, paragraph_qname(tag)?)
            } else {
                format!("<{prefix}:p>{content}</{prefix}:p>")
            }
        };
        let Some(p) = neighbour else {
            if let Some(empty) = &story.empty {
                return self.expand(empty.clone(), &markup);
            }
            if story.insertion == usize::MAX {
                return Err(unsupported("this ODP text story has no insertion point"));
            }
            self.push(story.insertion..story.insertion, Fragment::Markup(markup));
            return Ok(());
        };
        let mut at = if after { p.range.end } else { p.range.start };
        // A list item can contain several paragraphs or a sublist. Crossing
        // its boundary would insert past those paragraphs and return a wrong path.
        let adjacent = if after { next } else { previous };
        if let Some(item) = &p.item
            && !adjacent.is_some_and(|other| item.contains(&other.range.start))
            && let Some(wrapper) = p.wrappers.iter().rev().find(|w| w.item)
            && !wrapper.qname.ends_with("list-header")
        {
            let raw = &self.xml[wrapper.start_tag.clone()];
            let tag = StartTag::parse(raw)?;
            let mut skip = Vec::new();
            if let Some(key) = tag.key_of_local("start-value") {
                if after {
                    skip.push((key.to_owned(), None));
                } else {
                    // A restart belongs to the first item at this position.
                    self.tag(&wrapper.start_tag, key.to_owned(), None);
                }
            }
            markup = format!(
                "{}{markup}</{}>",
                tag.write(&skip, false, true),
                wrapper.qname
            );
            at = if after { item.end } else { item.start };
        }
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }

    pub(super) fn text_range(&self, pos: &TextPosition) -> Result<(Range<usize>, bool)> {
        if let Some((row, col)) = pos.story.cell {
            self.table_cell(&pos.story.object, row, col)?;
        }
        if let Some(p) = pos.paragraph {
            let run = self
                .paragraph(&pos.story, p)?
                .runs
                .get(pos.index)
                .ok_or_else(|| missing("run"))?;
            Ok((run.range(), run.kind == RunKind::Text))
        } else {
            Ok((self.paragraph(&pos.story, pos.index)?.range(), false))
        }
    }

    // Unwrapped character data on either side of a splice would become
    // one run. An explicit span keeps the new run addressable.
    fn text_fragment(&self, pos: &TextPosition, target: &TextPosition) -> Result<Fragment> {
        let (range, plain) = self.text_range(pos)?;
        let raw = &self.xml[range.clone()];
        if pos.paragraph.is_some()
            && !plain
            && (raw.contains(":bookmark-") || raw.contains(":reference-mark-"))
        {
            return Err(unsupported(
                "move the whole paragraph containing the paired bookmark or reference mark",
            ));
        }
        let original = if plain {
            let prefix = self.text_prefix()?;
            Fragment::Markup(format!("<{prefix}:span>{raw}</{prefix}:span>"))
        } else {
            Fragment::Relocated(range.clone())
        };
        // A prefix used by an inline child can be declared on its old
        // paragraph, frame or slide. Carry just the differing bindings.
        if pos.story == target.story && pos.paragraph == target.paragraph {
            return Ok(original);
        }
        let destination = if let Some(p) = target.paragraph {
            self.paragraph(&target.story, p)?.start_tag.end
        } else {
            let story = self.story(&target.story)?;
            story
                .paragraphs
                .get(target.index)
                .map_or(story.range.end, |p| p.range.start)
        };
        let old = Cursor::new(self.xml).before(range.start)?;
        let new = Cursor::new(self.xml).before(destination)?;
        let raw = original.bytes(self.xml);
        let start =
            crate::scene::parts::start_tag(raw, 0..raw.len()).ok_or_else(|| missing("text tag"))?;
        let mut local = Bindings::default();
        local.enter(&raw[start.clone()]);
        let mut changes = Vec::new();
        for &(prefix, uri) in old.0.iter().rev() {
            if local.uri(prefix).is_none()
                && old.uri(prefix) == Some(uri)
                && new.uri(prefix) != Some(uri)
            {
                let key = if prefix.is_empty() {
                    "xmlns".to_owned()
                } else {
                    format!("xmlns:{prefix}")
                };
                if !changes.iter().any(|(k, _)| k == &key) {
                    changes.push((key, Some(crate::scene::parts::unescape(uri.as_bytes()))));
                }
            }
        }
        if changes.is_empty() {
            return Ok(original);
        }
        let tag = &raw[start.clone()];
        let open = StartTag::parse(tag)?.write(&changes, tag.ends_with("/>"), false);
        Ok(Fragment::Markup(open + &raw[start.end..]))
    }

    pub(super) fn transfer_text(
        &mut self,
        from: &TextPosition,
        to: &TextPosition,
        action: TextAction,
    ) -> Result<()> {
        if from.paragraph.is_some() != to.paragraph.is_some() {
            return Err(invalid("an ODP run belongs in a paragraph"));
        }
        if let Some((row, col)) = to.story.cell {
            self.table_cell(&to.story.object, row, col)?;
        }
        if from.paragraph.is_none()
            && (self.paragraph(&from.story, from.index)?.level > 0
                || self
                    .story(&to.story)?
                    .paragraphs
                    .iter()
                    .any(|p| p.level > 0))
        {
            return self.transfer_paragraph(from, to, action);
        }
        let source = self.text_fragment(from, to)?;
        if action == TextAction::Swap {
            if from != to {
                self.push(self.text_range(from)?.0, self.text_fragment(to, from)?);
                self.push(self.text_range(to)?.0, source);
            }
            return Ok(());
        }
        let moving = matches!(action, TextAction::Move | TextAction::MoveBefore);
        if moving && from.story == to.story && from.paragraph == to.paragraph {
            let mut dest = from.clone();
            let mut next = from.clone();
            while dest.index != to.index {
                if dest.index < to.index {
                    next.index += 1;
                } else {
                    next.index -= 1;
                }
                self.push(self.text_range(&dest)?.0, self.text_fragment(&next, &dest)?);
                dest.index = next.index;
            }
            if from != to {
                self.push(self.text_range(to)?.0, source);
            }
            return Ok(());
        }
        let mut markup = source.bytes(self.xml).to_owned();
        if moving {
            let removal = if let Some(p) = from.paragraph {
                self.separate_runs(&from.story, p, from.index)?;
                self.text_range(from)?.0
            } else {
                self.keep_restart(&from.story, from.index, &Default::default())?;
                self.paragraph(&from.story, from.index)?.removal.clone()
            };
            self.push(removal, Fragment::Delete);
        } else {
            strip_ids(&mut markup)?;
        }
        if let Some(index) = to.paragraph {
            let p = self.paragraph(&to.story, index)?;
            if to.index > p.runs.len() {
                return Err(missing("run"));
            }
            if p.empty {
                return self.expand(p.range(), &markup);
            }
            let at = p
                .runs
                .get(to.index)
                .map_or(p.content.end, |r| r.range.start);
            self.push(at..at, Fragment::Markup(markup));
            Ok(())
        } else {
            self.insert_paragraph(
                &to.story,
                to.index,
                matches!(action, TextAction::CopyBefore | TextAction::MoveBefore),
                "",
                Some(markup),
            )
        }
    }
}

/// Keep IDs on the original so animation and link targets stay unique.
/// Only rewrite start tags that actually carry an identity.
fn strip_ids(markup: &mut String) -> Result<()> {
    if !markup.contains(":id") && !markup.contains("bookmark") && !markup.contains("reference-mark")
    {
        return Ok(());
    }
    let mut reader = Reader::from_str(markup);
    let mut result = String::new();
    let mut copied = 0;
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(|e| invalid(e.to_string()))? {
            Event::Start(element) | Event::Empty(element) => {
                let name = element.local_name();
                if name.as_ref().starts_with(b"bookmark")
                    || name.as_ref().starts_with(b"reference-mark")
                {
                    return Err(unsupported(
                        "remove the named bookmark or reference mark before copying this text",
                    ));
                }
                let end = reader.buffer_position() as usize;
                let raw = &markup[start..end];
                if raw.contains(":id") {
                    let tag = StartTag::parse(raw)?;
                    result.push_str(&markup[copied..start]);
                    result.push_str(&tag.write(&[], raw.ends_with("/>"), true));
                    copied = end;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    result.push_str(&markup[copied..]);
    *markup = result;
    Ok(())
}
