//! Plan changes by original effect ordinal. Existing groups and unrelated
//! sequences stay on the slide. New time nodes use IDs above all sequences.
use super::Playback;
use super::index::{Edits, Index, Issue, Plan, number};
use crate::animations::{self, Repeat, Trigger};
use std::collections::HashSet;
use std::ops::Range;

/// The nesting level an effect starts: none, a step or a click.
fn rank(p: &Playback) -> u8 {
    match p.timing.trigger {
        Trigger::WithPrevious => 0,
        Trigger::AfterPrevious => 1,
        Trigger::OnClick => 2,
    }
}

fn effect_end(start: u64, effect: &Playback) -> u64 {
    let e = &effect.timing;
    let count = match e.repeat {
        Some(Repeat::Finite(n)) => u64::from(n) / 1000,
        _ => 1,
    };
    let duration = u64::from(e.duration.as_milliseconds().unwrap_or(0))
        * count
        * if e.auto_reverse { 2 } else { 1 };
    start
        .saturating_add(u64::from(e.delay))
        .saturating_add(duration)
}

impl Index<'_> {
    // A click group has its own clock. The first remaining effect of a
    // step may be a with-effect after the original leader was removed.
    fn retime_clicks(&self, edits: &mut Edits, drop: &[bool], old: &[Playback]) {
        let (mut click, mut step, mut start, mut end, mut dirty) = (0, 0, 0, 0, false);
        for (&i, effect) in self.effects.iter().zip(old) {
            if self.attr(self.ancestor(i, 9), b"nodeType") != Some(b"interactiveSeq") {
                continue;
            }
            let group = self.ancestor(i, 6);
            if group != click {
                (click, step, start, end, dirty) = (group, 0, 0, 0, false);
            }
            if drop[self.tag(i).parent] {
                dirty = true;
                continue;
            }
            let current = self.ancestor(i, 3);
            if current != step {
                step = current;
                start = end;
                if dirty
                    && let Ok(cond) = self.condition(step)
                    && self
                        .attr(cond, b"delay")
                        .and_then(|d| number(d).ok())
                        .is_some()
                {
                    self.set(edits, cond, "delay", start.to_string());
                }
            }
            end = end.max(effect_end(start, effect));
        }
    }

    /// Drop what has lost all its content, from the inner groups outwards. An
    /// empty child list is invalid. The main sequence and the root go as a
    /// whole, but stay for the effects that are about to be added.
    #[inline(never)]
    pub(super) fn remove_empty(&self, drop: &mut [bool], adding: bool) {
        for i in (1..self.tags.len()).rev() {
            let t = self.tag(i);
            if t.name != b"p:childTnLst" || !self.all_dropped(drop, i) {
                continue;
            }
            let whole = t.parent == self.main || t.parent == self.root;
            if whole && adding {
                continue;
            }
            let outer = self.tag(t.parent).parent;
            let whole = whole
                || (self.tag(outer).name == b"p:seq"
                    && self.attr(t.parent, b"nodeType") == Some(b"interactiveSeq")
                    && self.children(t.parent).all(|j| {
                        j == i || matches!(self.tag(j).name, b"p:stCondLst" | b"p:endSync")
                    }))
                || (self.tag(outer).name == b"p:par"
                    && self
                        .children(t.parent)
                        .all(|j| j == i || self.tag(j).name == b"p:stCondLst"));
            drop[if whole { outer } else { i }] = true;
        }
    }

    fn all_dropped(&self, drop: &[bool], i: usize) -> bool {
        self.children(i).any(|j| drop[j]) && self.children(i).all(|j| drop[j])
    }

    // The first group starts when the shape is clicked. Later groups
    // wait for another click. Promote the next group if the first left.
    fn first_click(&self, edits: &mut Edits, drop: &[bool]) -> Plan<()> {
        for (i, tag) in self.tags.iter().enumerate() {
            if tag.name != b"p:childTnLst"
                || !self.children(i).next().is_some_and(|j| drop[j])
                || self.attr(tag.parent, b"nodeType") != Some(b"interactiveSeq")
            {
                continue;
            }
            if let Some(group) = self.children(i).find(|&j| !drop[j]) {
                let cond = self.condition(self.child(group, b"p:cTn")?)?;
                if self.attr(cond, b"delay") == Some(b"indefinite") {
                    self.set(edits, cond, "delay", "0".into());
                }
            } else {
                // The sequence's click navigation belongs to it. Other
                // siblings may carry data that has no surviving owner.
                let seq = self.tag(tag.parent).parent;
                if !drop[seq]
                    || self.children(seq).any(|j| {
                        j != tag.parent
                            && !matches!(self.tag(j).name, b"p:prevCondLst" | b"p:nextCondLst")
                    })
                {
                    return Err(Issue::Structure);
                }
            }
        }
        Ok(())
    }

    #[inline(never)]
    fn builds(
        &self,
        edits: &mut Edits,
        drop: &mut [bool],
        old: &[Playback],
        kept: &[Playback],
        added: &[Playback],
    ) -> Plan<()> {
        let mut used = HashSet::new();
        let key = |p: &Playback| p.timing.group_id.map(|g| (p.timing.shape_id, g.value()));
        used.extend(kept.iter().filter_map(key));
        let mut deleted = HashSet::new();
        for p in old {
            if let Some(k) = key(p)
                && !used.contains(&k)
            {
                deleted.insert(k);
            }
        }
        let list = self.child(1, b"p:bldLst").ok();
        let mut listed = HashSet::new();
        if let Some(list) = list {
            for i in self.children(list) {
                if matches!(
                    self.tag(i).name,
                    b"p:bldP" | b"p:bldGraphic" | b"p:bldDgm" | b"p:bldOleChart"
                ) && let (Some(sp), Some(gr)) = (self.attr(i, b"spid"), self.attr(i, b"grpId"))
                {
                    let build = (number(sp)?, number(gr)?);
                    drop[i] = deleted.contains(&build);
                    if !drop[i] {
                        listed.insert(build);
                    }
                }
            }
        }
        let entries = animations::builds(added, &mut listed);
        if let Some(list) = list {
            if !entries.is_empty() {
                self.append(edits, list, entries)?;
            } else if self.all_dropped(drop, list) {
                drop[list] = true;
            }
        } else if !entries.is_empty() {
            let after = self.tag(self.child(1, b"p:tnLst")?).end;
            edits.push((
                after..after,
                format!("<p:bldLst>{entries}</p:bldLst>").into_bytes(),
            ));
        }
        Ok(())
    }

    #[inline(never)]
    fn extend(
        &self,
        edits: &mut Edits,
        added: &[Playback],
        last: usize,
        step: Range<u64>,
        mut id: u32,
        limit: usize,
    ) -> Plan<()> {
        if self.main == 0 {
            id = id.checked_add(1).ok_or(Issue::Structure)?;
            let steps = animations::groups(added, id, 0, 0..0, id, &[], limit)?;
            let seq = format!(
                r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="{id}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{steps}</p:childTnLst></p:cTn>{}</p:seq>"#,
                animations::NAVIGATION
            );
            // PowerPoint leaves an empty root behind a removed animation.
            return match self.child(self.root, b"p:childTnLst") {
                Ok(list) => self.append(edits, list, seq),
                Err(_) if self.root != 0 && self.children(self.root).next().is_none() => {
                    let list = format!("<p:childTnLst>{seq}</p:childTnLst>");
                    self.append(edits, self.root, list)
                },
                Err(e) => Err(e),
            };
        }
        let depth = match added[0].timing.trigger {
            Trigger::OnClick => 0,
            _ if last == 0 => 0,
            Trigger::AfterPrevious => 1,
            Trigger::WithPrevious => 2,
        };
        let main_id = number(self.attr(self.main, b"id").ok_or(Issue::Structure)?)?;
        let steps = animations::groups(added, id, depth, step, main_id, &[], limit)?;
        if let Ok(list) = self.child(self.main, b"p:childTnLst") {
            let to = match depth {
                2 => self.ancestor(last, 2),
                1 => self.ancestor(last, 5),
                _ => list,
            };
            if self.tag(to).name != b"p:childTnLst" || (depth > 0 && self.ancestor(last, 8) != list)
            {
                return Err(Issue::Structure);
            }
            self.append(edits, to, steps)
        } else {
            self.append(
                edits,
                self.main,
                format!("<p:childTnLst>{steps}</p:childTnLst>"),
            )
        }
    }

    /// Whether the whole tree is gone once its time nodes are. Builds without
    /// any time node have nothing to build. Other content of the timing
    /// element stays in the slide.
    pub(super) fn drop_timing(&self, drop: &mut [bool]) -> bool {
        let Ok(list) = self.child(1, b"p:tnLst") else {
            return false;
        };
        if !self.all_dropped(drop, list) {
            return false;
        }
        for i in self.children(1) {
            drop[i] |= matches!(self.tag(i).name, b"p:tnLst" | b"p:bldLst");
        }
        self.all_dropped(drop, 1)
    }

    /// Whether `p` runs a command, which only an edit of the playback of
    /// `media` may move.
    fn is_command(&self, p: &Playback, media: bool) -> bool {
        match p.timing.effect.preset_class() {
            "mediacall" => !media,
            class => class == "verb",
        }
    }

    pub(super) fn splice(
        &self,
        old: &[Playback],
        kept: &[Playback],
        added: &[Playback],
        all: &[Playback],
        limit: usize,
        media: bool,
    ) -> Plan<Vec<u8>> {
        if self.effects.len() != old.len() {
            return Err(Issue::Structure);
        }
        let mut edits = Vec::new();
        let mut drop = vec![false; self.tags.len()];
        let mut id = self.max_id;
        let mut next = kept.iter().peekable();
        let (mut start, mut end, mut last) = (0u64, 0u64, 0);
        let mut regroup = false;
        let mut dirty = false;
        let mut removed_interactive = false;
        let mut lost = 0;
        for (k, &i) in self.effects.iter().enumerate() {
            let p = &old[k];
            let keep = next.next_if(|q| q.timing.order == p.timing.order);
            let remove_click = keep.is_none()
                && matches!(
                    p.timing.sequence_context,
                    animations::SequenceContext::Interactive { .. }
                );
            if keep != Some(p)
                && ((!self.in_main(i) && !remove_click)
                    || self.is_command(p, media)
                    || self.tag(self.tag(i).parent).name != b"p:par")
            {
                return Err(Issue::Structure);
            }
            let Some(q) = keep else {
                if self.children(self.tag(i).parent).any(|j| j != i) {
                    return Err(Issue::Structure);
                }
                drop[self.tag(i).parent] = true;
                if remove_click {
                    removed_interactive = true;
                    continue;
                }
                dirty = true;
                lost = lost.max(rank(p));
                continue;
            };
            if !self.in_main(i) {
                continue;
            }
            if p != q {
                self.change(&mut edits, i, p, q, &mut id)?;
                regroup |= p.timing.trigger != q.timing.trigger;
            }
            // The rest of a group that lost its first effect belongs to the
            // group before it, or starts along with the slide.
            regroup |= std::mem::take(&mut lost) > rank(q);
            if q.timing.trigger == Trigger::OnClick {
                start = 0;
                end = 0;
                dirty = false;
            } else if q.timing.trigger == Trigger::AfterPrevious {
                start = end;
                if dirty
                    && !regroup
                    && self.ancestor(i, 7) != self.main
                    && self.ancestor(i, 9) == self.main
                {
                    let cond = self.condition(self.ancestor(i, 3))?;
                    self.set(&mut edits, cond, "delay", start.to_string());
                }
            }
            dirty |= p.timing.duration != q.timing.duration
                || p.timing.delay != q.timing.delay
                || p.timing.auto_reverse != q.timing.auto_reverse
                || p.timing.repeat != q.timing.repeat;
            end = end.max(effect_end(start, q));
            last = i;
        }
        if next.next().is_some() {
            return Err(Issue::Structure);
        }
        self.remove_empty(&mut drop, !added.is_empty());
        if removed_interactive {
            self.first_click(&mut edits, &drop)?;
            self.retime_clicks(&mut edits, &drop, old);
        }
        self.builds(&mut edits, &mut drop, old, kept, added)?;
        if self.drop_timing(&mut drop) {
            return Ok(Vec::new());
        }
        if !added.is_empty() {
            self.extend(&mut edits, added, last, start..end, id, limit)?;
        }
        let patched = self.write(edits, &drop, limit)?;
        let out = if regroup {
            Self::regroup(&patched, all, limit, media).map_err(|_| Issue::Trigger)?
        } else {
            patched
        };
        // A condition outside the edited group may still refer to an
        // effect or behavior that was removed.
        if self.references {
            Index::read(&out)?;
        }
        Ok(out)
    }

    /// The tree with its edits, without the dropped elements.
    #[inline(never)]
    pub(super) fn write(&self, mut edits: Edits, drop: &[bool], limit: usize) -> Plan<Vec<u8>> {
        // The plan follows the document except within an effect and for the
        // few insertions at the end, so that hardly anything moves.
        for i in 1..edits.len() {
            let mut j = i;
            while j > 0 && edits[j - 1].0.start > edits[j].0.start {
                edits.swap(j - 1, j);
                j -= 1;
            }
        }
        let mut edits = edits.as_slice();
        let mut out = Vec::with_capacity(self.xml.len() + 256);
        let mut cursor = 0;
        let mut i = 1;
        loop {
            while i < self.tags.len() && !drop[i] {
                i += 1;
            }
            let end = self.tags.get(i).map_or(self.xml.len(), |t| t.lo);
            while let Some(((range, bytes), rest)) = edits.split_first()
                && range.start <= end
            {
                let kept = self.xml.get(cursor..range.start);
                out.extend_from_slice(kept.ok_or(Issue::Structure)?);
                out.extend_from_slice(bytes);
                cursor = range.end;
                edits = rest;
            }
            let kept = self.xml.get(cursor..end).ok_or(Issue::Structure)?;
            out.extend_from_slice(kept);
            let Some(tag) = self.tags.get(i) else {
                break;
            };
            cursor = tag.end;
            i = tag.next;
        }
        if out.len() > limit {
            return Err(Issue::Structure);
        }
        Ok(out)
    }

    #[inline(never)]
    fn regroup(patched: &[u8], all: &[Playback], limit: usize, media: bool) -> Plan<Vec<u8>> {
        let ix = Index::read(patched)?;
        let list = ix.child(ix.main, b"p:childTnLst")?;
        let main_id = number(ix.attr(ix.main, b"id").ok_or(Issue::Structure)?)?;
        let mut original = Vec::new();
        let mut main = Vec::new();
        let mut cursor = list + 1;
        for (&i, p) in ix.effects.iter().zip(all) {
            if !ix.in_main(i) {
                continue;
            }
            let par = ix.tag(i).parent;
            if ix.ancestor(i, 8) != list || ix.tag(par).name != b"p:par" || ix.is_command(p, media)
            {
                return Err(Issue::Structure);
            }
            ix.check_wrappers(cursor..par)?;
            cursor = ix.tag(par).next;
            let raw = &patched[ix.tag(par).range()];
            original.push(std::str::from_utf8(raw).map_err(|_| Issue::Structure)?);
            main.push(p.clone());
        }
        ix.check_wrappers(cursor..ix.tag(list).next)?;
        let out = animations::groups(&main, ix.max_id, 0, 0..0, main_id, &original, limit)?;
        let range = ix.tag(list).body();
        Ok(crate::opened::xml::splice(patched, &range, range.clone(), out.as_bytes())?.0)
    }
}
