//! Splice displayed text around inline objects, keeping their original XML.
use super::{Fragment, Paragraph, Planner, Range, Result, StoryRef, invalid, unsupported};
use crate::scene::{
    markup::append_text,
    scan::{Inline, InlineKind},
};

// The projection emits tabs and line breaks only for explicit
// elements. Count bytes without constructing Unicode pattern searchers.
#[inline(never)]
fn count(text: &str, control: u8) -> usize {
    text.bytes().filter(|&b| b == control).count()
}

impl Inline {
    fn covered(&self, r: &Range<usize>) -> bool {
        if self.display.is_empty() {
            r.start < self.display.start && self.display.start < r.end
        } else {
            r.start <= self.display.start && self.display.end <= r.end
        }
    }

    fn notice(&self) -> Option<&'static str> {
        Some(match self.kind {
            InlineKind::Link => "Text replacement removed an ODP hyperlink (text:a).",
            InlineKind::Field(i) => super::super::TEXT_FIELDS[usize::from(i)].1,
            InlineKind::Note => "Text replacement removed an ODP note (text:note).",
            InlineKind::Other => return None,
        })
    }
}

type Edit<'a> = (Range<usize>, &'a str);

// Keep identical text on both ends, including the common part of a
// multibyte string only up to the last complete character.
fn difference(old: &str, new: &str) -> Range<usize> {
    let start = old.floor_char_boundary(
        old.bytes()
            .zip(new.bytes())
            .take_while(|(a, b)| a == b)
            .count(),
    );
    let suffix = old[start..]
        .bytes()
        .rev()
        .zip(new[start..].bytes().rev())
        .take_while(|(a, b)| a == b)
        .count();
    let end = old.ceil_char_boundary(old.len() - suffix);
    start..end
}

impl Paragraph {
    /// Whether the indexed run is a recognized computed field.
    #[doc(hidden)]
    pub fn computed_field(&self, index: usize) -> bool {
        self.field(index).is_some()
    }

    fn field(&self, index: usize) -> Option<&Inline> {
        let run = self.runs.get(index)?;
        if run.kind != super::RunKind::Field {
            return None;
        }
        let i = self
            .objects
            .partition_point(|o| o.source.start < run.range.start);
        self.objects
            .get(i)
            .filter(|o| matches!(o.kind, InlineKind::Field(_)) && o.source.end <= run.range.end)
    }

    /// Whether a replacement needs the inline source index.
    #[doc(hidden)]
    pub fn rich_text(&self) -> bool {
        !self.objects.is_empty() || self.text.contains(['\t', '\n'])
    }

    /// Report objects covered by a replacement before publishing a batch.
    /// An unknown element cannot be removed as ordinary text.
    #[doc(hidden)]
    #[inline(never)]
    pub fn check_inline(&self, text: Option<&str>, notices: &mut Vec<&'static str>) -> bool {
        let edits = text.map(|t| self.differences(t)).unwrap_or_default();
        let mut rest = edits.as_slice();
        for object in &self.objects {
            while rest
                .first()
                .is_some_and(|(r, _)| r.end <= object.display.start)
            {
                rest = &rest[1..];
            }
            if text.is_none() || rest.first().is_some_and(|(r, _)| object.covered(r)) {
                let Some(message) = object.notice() else {
                    return false;
                };
                if !notices.contains(&message) {
                    notices.push(message)
                }
            }
        }
        true
    }

    /// Whether a paragraph-wide search needs to cross an inline boundary.
    /// Matches within a link edit the label through the ordinary link writer.
    #[doc(hidden)]
    #[inline(never)]
    pub fn crosses_inline(&self, range: &Range<usize>) -> bool {
        let i = self
            .objects
            .partition_point(|o| o.display.end <= range.start);
        if self.text[range.clone()].contains(['\t', '\n']) {
            return true;
        }
        let Some(o) = self.objects.get(i) else {
            return false;
        };
        if o.display.start >= range.end {
            return false;
        }
        if o.kind == InlineKind::Link {
            if self.objects.len() > 1
                && matches!(self.runs.as_slice(),[r] if r.kind==super::RunKind::Link)
            {
                return false;
            }
            // Keep split anchors on the existing label-editing path.
            // The producer may store the intervening space inside either anchor.
            let adjacent = |left: &Inline, right: &Inline| {
                left.kind == InlineKind::Link
                    && right.kind == InlineKind::Link
                    && self
                        .text
                        .get(left.display.end..right.display.start)
                        .is_some_and(|gap| gap.trim().is_empty())
            };
            if self
                .objects
                .get(i + 1)
                .is_some_and(|next| adjacent(o, next) && range.end <= next.display.end)
                || i > 0 && adjacent(&self.objects[i - 1], o) && range.end <= o.display.end
            {
                return false;
            }
            if o.display.start <= range.start && range.end <= o.display.end {
                return range == &o.display;
            }
        }
        true
    }

    // Matching displays inside the changed region are anchors too. Bound
    // unsuccessful searches when many former objects have disappeared.
    fn differences<'a>(&self, text: &'a str) -> Vec<Edit<'a>> {
        let old = self.text();
        let mut changed = difference(old, text);
        // A common prefix or suffix can end inside a computed value.
        // Its XML is indivisible, including any coincidentally equal digits.
        for o in &self.objects {
            let r = &o.display;
            if o.kind == InlineKind::Link {
                continue;
            }
            if r.start < changed.start && changed.start < r.end {
                changed.start = r.start;
            }
            if r.start < changed.end && changed.end < r.end {
                changed.end = r.end;
            }
        }
        let mut rest = &text[changed.start..text.len() - (old.len() - changed.end)];
        let mut edits = Vec::new();
        let mut budget = text.len().saturating_mul(2);
        for object in &self.objects {
            let range = &object.display;
            if range.is_empty() || range.start < changed.start || range.end > changed.end {
                continue;
            }
            let label = &old[range.clone()];
            let Some(at) = rest[..rest.floor_char_boundary(budget.min(rest.len()))].find(label)
            else {
                budget = budget.saturating_sub(rest.len());
                continue;
            };
            if old[changed.start..range.start] != rest[..at] {
                gap(&mut edits, old, changed.start..range.start, &rest[..at]);
            }
            changed.start = range.end;
            rest = &rest[at + label.len()..];
        }
        if old[changed.clone()] != *rest {
            gap(&mut edits, old, changed, rest);
        }
        edits
    }
}

// Literal XML whitespace never projects to a tab or line break. Keep
// those characters in the gaps between edits. The indexed piece still
// identifies the complete source element, including a separate end tag.
fn gap<'a>(edits: &mut Vec<Edit<'a>>, old: &str, mut range: Range<usize>, mut text: &'a str) {
    let start = range.start;
    let mut absent = [false; 2];
    for (i, control) in old[range.clone()].bytes().enumerate() {
        if !matches!(control, b'\t' | b'\n') {
            continue;
        }
        let missing = &mut absent[usize::from(control == b'\n')];
        if *missing {
            continue;
        }
        let Some(at) = text.bytes().position(|b| b == control) else {
            *missing = true;
            continue;
        };
        if old[range.start..start + i] != text[..at] {
            edits.push((range.start..start + i, &text[..at]));
        }
        range.start = start + i + 1;
        text = &text[at + 1..];
    }
    if old[range.clone()] != *text {
        edits.push((range, text));
    }
}

impl crate::scene::Story {
    /// Keep existing manual breaks within their paragraphs when the new
    /// story has the same line boundaries.
    #[doc(hidden)]
    pub fn replacement_lines<'a>(&self, text: &'a str) -> Vec<&'a str> {
        let mut lines = Vec::new();
        let mut breaks = text
            .bytes()
            .enumerate()
            .filter_map(|(i, b)| (b == b'\n').then_some(i));
        let mut start = 0;
        let mut available = count(text, b'\n')
            .saturating_add(1)
            .saturating_sub(self.paragraphs.len());
        for p in &self.paragraphs {
            let keep = available.min(count(&p.text, b'\n'));
            available -= keep;
            let Some(end) = breaks.nth(keep) else {
                break;
            };
            lines.push(&text[start..end]);
            start = end + 1;
        }
        for end in breaks {
            lines.push(&text[start..end]);
            start = end + 1;
        }
        lines.push(&text[start..]);
        lines
    }
}

impl Planner<'_> {
    pub(in crate::scene::change) fn replace_field(
        &mut self,
        p: &Paragraph,
        index: usize,
        text: &str,
    ) -> Result<()> {
        let field = p.field(index).ok_or_else(super::super::dropped)?;
        let prefix = self.inline_prefix(&p.start_tag)?;
        let mut span = String::new();
        let direct = p.runs[index].range == field.source;
        if direct {
            span.push_str(&format!("<{prefix}:span>"));
        }
        append_text(&mut span, prefix, text)?;
        if direct {
            span.push_str(&format!("</{prefix}:span>"));
        }
        self.removed(field)?;
        self.push(field.source.clone(), fragment(span));
        Ok(())
    }

    pub(in crate::scene::change) fn replace_inline(
        &mut self,
        at: &StoryRef,
        index: Option<usize>,
        text: &str,
        matches: &[Range<usize>],
    ) -> Result<()> {
        if let Some(index) = index {
            let p = self.paragraph(at, index)?;
            self.splice_inline(p, text, matches)?;
        } else {
            let story = self.story(at)?;
            if !story.replaceable {
                return Err(unsupported(
                    "edit the individual paragraphs of this mixed ODP text box",
                ));
            }
            if !text.is_empty() && at.cell.is_none() {
                self.activate_placeholder(at)?;
            }
            let lines = story.replacement_lines(text);
            let paragraphs = story.paragraphs();
            let mut cut = 0;
            for (i, p) in paragraphs.iter().enumerate() {
                if let Some(line) = lines.get(i) {
                    if p.empty {
                        self.set_paragraph_text(at, i, line)?;
                    } else if *line != p.text() {
                        self.splice_inline(p, line, &[])?;
                    }
                } else {
                    for object in &p.objects {
                        self.removed(object)?;
                    }
                    // Drop each unused branch just once, keeping every
                    // wrapper that still owns a retained paragraph.
                    if p.range.start >= cut {
                        let last = paragraphs[lines.len() - 1].range.end;
                        let range = if let Some(w) =
                            p.wrappers.iter().find(|w| w.start_tag.start >= last)
                        {
                            w.start_tag.start..self.wrapper_end(w.start_tag.start)?
                        } else {
                            p.range()
                        };
                        cut = range.end;
                        self.push(range, Fragment::Delete);
                    }
                }
            }
            for line in lines.iter().skip(paragraphs.len()) {
                self.insert_paragraph(at, paragraphs.len(), false, line, None)?;
            }
        }
        Ok(())
    }

    pub(super) fn removed(&mut self, object: &Inline) -> Result<()> {
        if let Some(message) = object.notice() {
            if !self.removed_inline.contains(&message) {
                self.removed_inline.push(message);
            }
            Ok(())
        } else {
            Err(unsupported("edit the runs around the embedded ODP object"))
        }
    }

    fn splice_inline(&mut self, p: &Paragraph, text: &str, matches: &[Range<usize>]) -> Result<()> {
        let edits = if matches.is_empty() {
            p.differences(text)
        } else {
            matches.iter().cloned().map(|r| (r, text)).collect()
        };
        let old = p.text();
        let mut prev = 0;
        for (r, _) in &edits {
            if prev > r.start || old.get(r.clone()).is_none() {
                return Err(invalid("invalid ODP text selection"));
            }
            prev = r.end;
        }
        let prefix = self.inline_prefix(&p.start_tag)?;

        // A literal XML space may start or stop being visible when its
        // neighbour disappears. The index also records redundant spaces
        // folded into that same gap across more than one element.
        let edge = |x: &crate::scene::scan::Piece| {
            x.literal
                && (edits
                    .first()
                    .is_some_and(|(r, t)| r.start == 0 && r.end == x.display.start && t.is_empty())
                    || edits.last().is_some_and(|(r, t)| {
                        r.end == old.len()
                            && (r.start == x.display.end && t.is_empty()
                                || x.display.is_empty()
                                    && x.display.start == old.len()
                                    && !t.is_empty())
                    })
                    // Removing the word between two spaces joins them.
                    || !x.display.is_empty()
                        && edits
                            .binary_search_by_key(&x.display.start, |(r, _)| r.end)
                            .is_ok_and(|i| {
                                let (r, t) = &edits[i];
                                t.is_empty() && old[..r.start].ends_with([' ', '\t', '\n'])
                            }))
        };
        let mut objects = p.objects.iter().peekable();
        let mut changes = edits.iter().peekable();
        let pieces = &self.scene.inline;
        let mut i = pieces.partition_point(|x| x.source.start < p.content.start);
        let mut after = p.content.start;
        // Where the last rewritten text ended. Spaces folded into it would
        // show after the new text, so their pieces are rewritten as well.
        let mut rewritten = None;
        loop {
            let piece = pieces.get(i).filter(|x| x.source.start < p.content.end);
            let object = objects
                .peek()
                .filter(|o| piece.is_none_or(|x| o.source.start <= x.source.start));
            let (source, display, anchor) = if let Some(&object) = object {
                let range = &object.display;
                if let Some((r, s)) = changes.peek().copied()
                    && r.is_empty()
                    && r.start == range.start
                    && !range.is_empty()
                {
                    write(
                        &mut self.edits,
                        prefix,
                        object.source.start..object.source.start,
                        s,
                    )?;
                    rewritten = Some(range.start);
                    changes.next();
                }
                let touched = changes
                    .peek()
                    .is_some_and(|(r, _)| r.start < range.end && range.start < r.end);
                objects.next();
                if touched {
                    if let Some((r, _)) = changes.peek()
                        && (r.start > range.start || r.end < range.end)
                    {
                        if object.kind == InlineKind::Link {
                            continue;
                        }
                        return Err(unsupported("select the entire ODP field to replace it"));
                    }
                    self.removed(object)?;
                }
                while i < pieces.len() && pieces[i].source.start < object.source.end {
                    let piece = &pieces[i];
                    if !touched && object.kind == InlineKind::Link && edge(piece) {
                        self.push(piece.source.clone(), Fragment::Delete);
                        // Impress stores explicit spaces outside the link.
                        let pos = if piece.display.start == range.start {
                            object.source.start
                        } else {
                            object.source.end
                        };
                        if !piece.display.is_empty() {
                            write(&mut self.edits, prefix, pos..pos, " ")?;
                        }
                    } else if !touched
                        && object.kind == InlineKind::Link
                        && rewritten.is_some_and(|end| piece.folds_into(end, old))
                    {
                        let text = &old[piece.display.clone()];
                        write(&mut self.edits, prefix, piece.source.clone(), text)?;
                    }
                    i += 1;
                }
                if !touched {
                    after = object.source.end;
                    continue;
                }
                (object.source.clone(), range.clone(), true)
            } else if let Some(piece) = piece {
                i += 1;
                (piece.source.clone(), piece.display.clone(), false)
            } else {
                break;
            };
            after = source.end;
            let mut at = display.start;
            let mut replacement = String::new();
            let mut modified = anchor
                || piece.is_some_and(|x| {
                    edge(x) || rewritten.is_some_and(|end| x.folds_into(end, old))
                });
            while let Some((r, value)) = changes.peek().copied() {
                if r.start >= display.end {
                    break;
                }
                modified = true;
                if r.start >= at {
                    replacement.push_str(&old[at..r.start]);
                    replacement.push_str(value);
                }
                at = r.end.min(display.end);
                if r.end > display.end {
                    break;
                }
                changes.next();
            }
            if modified {
                replacement.push_str(&old[at..display.end]);
                write(&mut self.edits, prefix, source, &replacement)?;
                rewritten = Some(display.end);
            }
        }
        for (r, s) in changes {
            if !r.is_empty() || r.start != old.len() {
                return Err(invalid("incomplete ODP text selection"));
            }
            write(&mut self.edits, prefix, after..after, s)?;
        }
        Ok(())
    }
}

fn write(
    out: &mut Vec<(Range<usize>, Fragment)>,
    prefix: &str,
    source: Range<usize>,
    text: &str,
) -> Result<()> {
    let mut s = String::new();
    append_text(&mut s, prefix, text)?;
    out.push((source, fragment(s)));
    Ok(())
}

fn fragment(s: String) -> Fragment {
    if s.is_empty() {
        Fragment::Delete
    } else if s.contains('<') {
        Fragment::Markup(s)
    } else {
        Fragment::Text(s)
    }
}
