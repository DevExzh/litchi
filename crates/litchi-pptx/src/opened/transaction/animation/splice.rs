//! Plan changes by original effect ordinal. Existing groups and unrelated
//! sequences stay on the slide. New time nodes use IDs above all sequences.
use super::index::{Edits, Index, number};
use super::{Playback, Result, unsupported};
use crate::animations::{self, Repeat, Trigger};
use std::collections::HashSet;

impl Index<'_> {
    fn remove_empty(&self, drop: &mut [bool]) {
        for i in (1..self.tags.len()).rev() {
            let t = self.tags[i];
            if t.name == b"p:childTnLst"
                && self.in_main(i)
                && t.parent != self.main
                && self.children(i).any(|j| drop[j])
                && self.children(i).all(|j| drop[j])
            {
                let par = self.tags[t.parent].parent;
                if self.tags[par].name == b"p:par"
                    && self
                        .children(t.parent)
                        .all(|j| j == i || self.tags[j].name == b"p:stCondLst")
                {
                    drop[par] = true;
                }
            }
        }
    }

    fn builds(
        &self,
        edits: &mut Edits,
        drop: &mut [bool],
        old: &[Playback],
        kept: &[Playback],
        added: &[Playback],
    ) -> Result<()> {
        let entries = animations::builds(added);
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
        if let Ok(list) = self.child(1, b"p:bldLst") {
            for i in self.children(list) {
                if matches!(
                    self.tags[i].name,
                    b"p:bldP" | b"p:bldGraphic" | b"p:bldDgm" | b"p:bldOleChart"
                ) && let (Some(sp), Some(gr)) = (self.attr(i, b"spid"), self.attr(i, b"grpId"))
                    && deleted.contains(&(number(sp)?, number(gr)?))
                {
                    drop[i] = true;
                }
            }
            if !entries.is_empty() {
                self.append(edits, list, entries)?;
            } else if self.children(list).any(|i| drop[i]) && self.children(list).all(|i| drop[i]) {
                drop[list] = true;
            }
        } else if !entries.is_empty() {
            let after = self.tags[self.child(1, b"p:tnLst")?].end;
            edits.push((
                after..after,
                format!("<p:bldLst>{entries}</p:bldLst>").into_bytes(),
            ));
        }
        Ok(())
    }

    fn extend(
        &self,
        edits: &mut Edits,
        added: &[Playback],
        last: usize,
        end: u64,
        mut id: u32,
        limit: usize,
    ) -> Result<()> {
        if self.main == 0 {
            let list = self.child(self.root, b"p:childTnLst")?;
            id += 1;
            let steps = animations::groups(added, id, 0, 0, limit)?;
            let seq = format!(
                r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="{id}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{steps}</p:childTnLst></p:cTn>{}</p:seq>"#,
                animations::NAVIGATION
            );
            return self.append(edits, list, seq);
        }
        let depth = match added[0].timing.trigger {
            Trigger::OnClick => 0,
            _ if last == 0 => 0,
            Trigger::AfterPrevious => 1,
            Trigger::WithPrevious => 2,
        };
        let main_id = number(self.attr(self.main, b"id").ok_or_else(unsupported)?)?;
        let mut steps = animations::groups(added, id, depth, end, limit)?;
        if depth == 0 && added[0].timing.trigger != Trigger::OnClick && main_id != 2 {
            steps = steps.replacen(
                r#"<p:tn val="2"/>"#,
                &format!(r#"<p:tn val="{main_id}"/>"#),
                1,
            );
        }
        if let Ok(list) = self.child(self.main, b"p:childTnLst") {
            let to = match depth {
                2 => self.ancestor(last, 2),
                1 => self.ancestor(last, 5),
                _ => list,
            };
            if self.tags[to].name != b"p:childTnLst"
                || (depth > 0 && self.ancestor(last, 8) != list)
            {
                return Err(unsupported());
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

    pub(super) fn splice(
        &self,
        old: &[Playback],
        kept: &[Playback],
        added: &[Playback],
        limit: usize,
    ) -> Result<Vec<u8>> {
        if self.effects.len() != old.len()
            || self.max_id > u32::MAX - 100_000
                && (!added.is_empty()
                    || kept.len() == old.len()
                        && old.iter().zip(kept).any(|(a, b)| {
                            a.timing.trigger != b.timing.trigger
                                || a.timing.effect != b.timing.effect
                                || a.timing.direction != b.timing.direction
                                || a.motion_path != b.motion_path
                        }))
        {
            return Err(unsupported());
        }
        let mut edits = Vec::new();
        let mut drop = vec![false; self.tags.len()];
        let mut id = self.max_id;
        let mut next = kept.iter().peekable();
        let (mut start, mut end, mut last) = (0u64, 0u64, 0);
        let mut regroup = false;
        let mut dirty = false;
        for (k, &i) in self.effects.iter().enumerate() {
            let p = &old[k];
            let keep = next.next_if(|q| q.timing.order == p.timing.order);
            if keep != Some(p)
                && (!self.in_main(i)
                    || matches!(p.timing.effect.preset_class(), "mediacall" | "verb")
                    || self.tags[self.tags[i].parent].name != b"p:par")
            {
                return Err(unsupported());
            }
            let Some(q) = keep else {
                drop[self.tags[i].parent] = true;
                dirty = true;
                continue;
            };
            if !self.in_main(i) {
                continue;
            }
            if p != q {
                self.change(&mut edits, i, p, q, &mut id)?;
                regroup |= p.timing.trigger != q.timing.trigger;
            }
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
            dirty |= p != q;
            let e = &q.timing;
            let count = match e.repeat {
                Some(Repeat::Finite(n)) => u64::from(n) / 1000,
                _ => 1,
            };
            let duration = u64::from(e.duration.as_milliseconds().unwrap_or(0))
                * count
                * if e.auto_reverse { 2 } else { 1 };
            end = end.max(
                start
                    .saturating_add(u64::from(e.delay))
                    .saturating_add(duration),
            );
            last = i;
        }
        if next.next().is_some() {
            return Err(unsupported());
        }
        self.remove_empty(&mut drop);
        self.builds(&mut edits, &mut drop, old, kept, added)?;
        if !added.is_empty() {
            self.extend(&mut edits, added, last, end, id, limit)?;
        }
        let mut skip = 0;
        for (i, t) in self.tags.iter().enumerate() {
            if drop[i] && i >= skip {
                edits.push((t.range(), Vec::new()));
                skip = t.next;
            }
        }
        if edits.iter().fold(self.xml.len(), |n, (r, b)| {
            n.saturating_sub(r.len()).saturating_add(b.len())
        }) > limit
        {
            return Err(unsupported());
        }
        let patched = super::super::action_extras::splice(self.xml, edits)?;
        // Only discard an empty shell we authored. A custom root, its
        // attributes and any opaque siblings must stay in the slide.
        if kept.is_empty() && added.is_empty() && animations::empty_shell(&patched) {
            return Ok(Vec::new());
        }
        if regroup {
            return self.regroup(&patched, kept, id, limit);
        }
        Ok(patched)
    }

    fn regroup(&self, patched: &[u8], kept: &[Playback], id: u32, limit: usize) -> Result<Vec<u8>> {
        let ix = Index::read(patched)?;
        let list = ix.child(ix.main, b"p:childTnLst")?;
        if !ix.effects.iter().all(|&i| ix.in_main(i)) || ix.effects.len() != kept.len() {
            return Err(unsupported());
        }
        let generated = animations::groups(kept, id, 0, 0, limit)?;
        let container = format!("<p:timing>{generated}</p:timing>");
        let groups = Index::read(container.as_bytes())?;
        let mut changes = Vec::new();
        for (&from, &to) in ix.effects.iter().zip(&groups.effects) {
            let original = ix.tags[ix.tags[from].parent].range();
            changes.push((
                groups.tags[groups.tags[to].parent].range(),
                patched[original].to_vec(),
            ));
        }
        let out = super::super::action_extras::splice(container.as_bytes(), changes)?;
        let range = ix.tags[list].body();
        Ok(crate::opened::xml::splice(patched, &range, range.clone(), &out[10..out.len() - 11])?.0)
    }
}
