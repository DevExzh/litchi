//! Rejoin the source list paths of neighbouring paragraphs after a transfer.
use super::{
    Fragment, Paragraph, Planner, Result, StartTag, TextAction, TextPosition, invalid, missing,
    strip_ids,
};
use quick_xml::{Reader, events::Event};
use std::collections::HashSet;

fn root(p: &Paragraph) -> usize {
    p.wrappers
        .first()
        .map_or(p.range.start, |w| w.start_tag.start)
}

/// Collect the paragraphs that follow another one in the same list item.
/// They have no bullet or number of their own.
fn continuations(paragraphs: &[Paragraph], out: &mut HashSet<usize>) {
    out.extend(paragraphs.windows(2).filter_map(|pair| {
        let item = pair[1].wrappers.last()?;
        pair[0]
            .wrappers
            .iter()
            .any(|w| w.start_tag == item.start_tag)
            .then_some(pair[1].range.start)
    }));
}

impl<'a> Planner<'a> {
    pub(super) fn wrapper_end(&self, start: usize) -> Result<usize> {
        let mut reader = Reader::from_str(&self.xml[start..]);
        if let Event::Start(tag) = reader.read_event().map_err(|e| invalid(e.to_string()))? {
            reader
                .read_to_end(tag.name())
                .map_err(|e| invalid(e.to_string()))?;
        }
        Ok(start + reader.buffer_position() as usize)
    }

    pub(super) fn transfer_paragraph(
        &mut self,
        from: &TextPosition,
        to: &TextPosition,
        action: TextAction,
    ) -> Result<()> {
        let source = self.paragraph(&from.story, from.index)?;
        let story = self.story(&to.story)?;
        let copy = matches!(action, TextAction::Copy | TextAction::CopyBefore);
        let same = from.story == to.story;
        if !copy && from == to {
            return Ok(());
        }
        let mut order: Vec<_> = story.paragraphs.iter().collect();
        let mut continued = HashSet::new();
        continuations(&story.paragraphs, &mut continued);
        continuations(&self.story(&from.story)?.paragraphs, &mut continued);
        if to.index > order.len()
            || to.index == order.len() && !copy && (same || action == TextAction::Swap)
        {
            return Err(missing("paragraph"));
        }
        let mut markup = self.text_fragment(from, to)?.bytes(self.xml).to_owned();
        if copy {
            strip_ids(&mut markup)?;
        }
        if action == TextAction::Swap {
            if same {
                order.swap(from.index, to.index);
            } else {
                let mut other: Vec<_> = self.story(&from.story)?.paragraphs.iter().collect();
                other[from.index] = order[to.index];
                order[to.index] = source;
                let opposite = self.text_fragment(to, from)?;
                self.write_list(from, &other, &continued, opposite.bytes(self.xml), false)?;
            }
        } else {
            if !copy {
                if same {
                    order.remove(from.index);
                } else {
                    self.push(source.removal.clone(), Fragment::Delete);
                }
            }
            order.insert(to.index, source);
        }
        self.write_list(to, &order, &continued, &markup, copy)
    }

    fn write_list(
        &mut self,
        dest: &TextPosition,
        order: &[&Paragraph],
        continued: &HashSet<usize>,
        incoming: &str,
        copy: bool,
    ) -> Result<()> {
        let story = self.story(&dest.story)?;
        let old = &story.paragraphs;
        // Keep complete, untouched lists and any other drawing content
        // outside the affected range out of the splice.
        let mut begin = 0;
        while begin < dest.index && begin < old.len() && old[begin].range == order[begin].range {
            begin += 1;
        }
        while begin > 0 && begin < old.len() && root(&old[begin - 1]) == root(&old[begin]) {
            begin -= 1;
        }
        let (mut end, mut limit) = (old.len(), order.len());
        while limit > dest.index + 1 && end > begin && old[end - 1].range == order[limit - 1].range
        {
            end -= 1;
            limit -= 1;
        }
        while end < old.len() && end > 0 && root(&old[end - 1]) == root(&old[end]) {
            end += 1;
            limit += 1;
        }
        let start = old.get(begin).map_or(story.range.end, root);
        let mut stop = start;
        if end > begin {
            let last = &old[end - 1];
            stop = last.range.end;
            if let Some(w) = last.wrappers.first() {
                stop = self.wrapper_end(w.start_tag.start)?;
            }
        }
        let mut out = String::new();
        // The wrappers left open, by the offset of their source tag.
        let mut open: Vec<(usize, String)> = Vec::new();
        let mut opened = HashSet::new();
        let mut cursor = start;
        for i in begin..=limit {
            let current = if i == limit {
                &[][..]
            } else {
                &order[i].wrappers
            };
            let own = i == limit || !continued.contains(&order[i].range.start);
            let mut common = open
                .iter()
                .zip(current)
                .take_while(|((start, _), w)| *start == w.start_tag.start)
                .count();
            if own {
                // Every paragraph with a bullet of its own starts an item.
                if common == current.len() && common > 0 {
                    common -= 1;
                }
            } else if common + 1 == current.len() && open.len() > common {
                // A continuation joins the item that is open in its list.
                common += 1;
            }
            for (_, qname) in open.drain(common..).rev() {
                out.push_str(&format!("</{qname}>"));
            }
            if i != dest.index || order.len() == old.len() {
                let slot = i - usize::from(i > dest.index && order.len() > old.len());
                let until = if slot == end {
                    stop
                } else {
                    old[slot].range.start
                };
                keep_extras(&self.xml[cursor..until], &mut out)?;
                if slot < end {
                    cursor = old[slot].range.end;
                }
            }
            if i == limit {
                break;
            }
            for (level, w) in current.iter().enumerate().skip(common) {
                let raw = &self.xml[w.start_tag.clone()];
                if !own && level + 1 == current.len() {
                    // Without its item, it stays unnumbered in a header.
                    let qname = format!("{}:list-header", self.text_prefix()?);
                    out.push_str(&format!("<{qname}>"));
                    open.push((w.start_tag.start, qname));
                    break;
                }
                open.push((w.start_tag.start, w.qname.clone()));
                // A shared ancestor stays in the old story. Keep its ID
                // there, and on just one half when splitting it locally.
                let retained = i == dest.index
                    && (copy
                        || !story.range.contains(&w.start_tag.start)
                            && !order[i].removal.contains(&w.start_tag.start));
                let duplicate = retained || !opened.insert(w.start_tag.start);
                let parent = w.item && level + 1 < current.len();
                if duplicate || parent {
                    let tag = StartTag::parse(raw)?;
                    let change = if parent {
                        tag.key_of_local("start-value")
                            .map(|k| (k.to_owned(), None))
                    } else if !w.item && !retained && tag.key_of_local("continue-list").is_none() {
                        Some((
                            format!("{}:continue-numbering", self.text_prefix()?),
                            Some("true".into()),
                        ))
                    } else {
                        None
                    };
                    out.push_str(&tag.write(change.as_slice(), false, duplicate));
                } else {
                    out.push_str(raw);
                }
            }
            out.push_str(if i == dest.index {
                incoming
            } else {
                &self.xml[order[i].range()]
            });
        }
        if let Some(empty) = &story.empty {
            return self.expand(empty.clone(), &out);
        }
        self.push(start..stop, Fragment::Markup(out));
        Ok(())
    }
}

// Only list boundaries are rebuilt. Preserve comments, extension elements
// and other source material between the original paragraph positions.
fn keep_extras(gap: &str, out: &mut String) -> Result<()> {
    if gap.is_empty() {
        return Ok(());
    }
    let mut reader = Reader::from_str(gap);
    reader.config_mut().allow_unmatched_ends = true;
    reader.config_mut().check_end_names = false;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|e| invalid(e.to_string()))?;
        let list = |local: &[u8]| matches!(local, b"list" | b"list-item" | b"list-header");
        match event {
            Event::Start(t) if list(t.local_name().as_ref()) => continue,
            Event::End(t) if list(t.local_name().as_ref()) => continue,
            Event::Text(t) if t.iter().all(u8::is_ascii_whitespace) => continue,
            Event::Eof => return Ok(()),
            _ => out.push_str(&gap[start..reader.buffer_position() as usize]),
        }
    }
}
