//! Try the final command order, reserving the content of a plain sheet
//! replay before spending any of its room on additional rules or names.
use super::{
    BatchItem, EXTENSION, HIDDEN, LINKED, Label, NAMES, Out, PREFIX, RULES, Sheets, TABLES,
    USED_TABLES, blocks, extent, fallback, order, place, trial,
};

pub(super) struct Plan<'a> {
    pub(super) labels: &'a [Label],
    pub(super) by_rank: &'a [usize],
    pub(super) sheets: &'a mut Sheets,
}

impl Plan<'_> {
    fn label(&self, rank: u32) -> &Label {
        &self.labels[self.by_rank[rank as usize - 1]]
    }

    pub(super) fn settle(
        &mut self,
        out: &mut Out,
        mut ranks: Vec<u32>,
        near: bool,
        protected: u32,
        mut back: Vec<usize>,
    ) {
        // Save only the ranks, never a copy of the commands. If the first
        // trial refuses its required sequence, exactly that sequence remains.
        if !back.is_empty() {
            let mut old = ranks.iter();
            back.retain(|_| *old.next().unwrap() <= protected);
        }
        let mut base = Vec::with_capacity(ranks.len());
        for rank in &mut ranks {
            if *rank <= protected {
                base.push(*rank);
            }
            *rank = rank.saturating_sub(protected);
        }
        if self.attempt(out, &mut ranks, near, protected) {
            return;
        }
        if !back.is_empty() {
            let mut positions: Vec<_> = (0..back.len()).collect();
            positions.sort_by_key(|&i| back[i]);
            order::permute(&mut out.items, &mut base, positions);
        }
        // The indexed updates need every preceding addition. When even
        // that prefix is too expensive, switch to standalone linked bars.
        self.standalone(&mut out.items, &mut base);
        if !self.attempt(out, &mut base, true, 0) {
            // A merge placed back on an anchor can itself invalidate the
            // grid. Keep a tested prefix, with the dump header always first.
            let mut prefix = (0..out.items.len() as u32).collect();
            trial::settle(
                out.format,
                &mut out.items,
                &mut prefix,
                true,
                &order::history,
                &mut |_, rank, item| {
                    let path = item.path.as_deref().or(item.parent.as_deref());
                    let sheet = path.and_then(super::sheet_number).unwrap_or(0);
                    let (what, count) = if item.kind.as_deref() == Some("cells") {
                        (super::CELLS, blocks::count(&item))
                    } else {
                        ("sheet content", extent(&item))
                    };
                    self.sheets
                        .skipped
                        .count_ranked(rank, sheet, what, count, &|| place(&item));
                },
            );
        }
    }

    fn attempt(&mut self, out: &mut Out, ranks: &mut Vec<u32>, near: bool, offset: u32) -> bool {
        trial::settle(
            out.format,
            &mut out.items,
            ranks,
            near,
            &order::history,
            &mut |items, rank, item| {
                let rank = rank + offset;
                let label = &self.labels[self.by_rank[rank as usize - 1]];
                self.sheets.unnamed.extend(label.name);
                let skipped = &mut self.sheets.skipped;
                let list = item
                    .props
                    .as_ref()
                    .and_then(|p| p.get(crate::Key::wire("merge")));
                if let Some(list) = list.and_then(crate::PropValue::as_text) {
                    fallback(items, label.sheet, list, skipped);
                } else {
                    let count = if item.kind.as_deref() == Some("cells") {
                        blocks::count(&item)
                    } else {
                        extent(&item)
                    };
                    let what = match label.what {
                        USED_TABLES => TABLES,
                        HIDDEN => NAMES,
                        LINKED => RULES,
                        other => other,
                    };
                    skipped.count_ranked(rank, label.sheet, what, count, &|| place(&item));
                }
            },
        )
    }

    fn standalone(&mut self, items: &mut Vec<BatchItem<'static>>, ranks: &mut Vec<u32>) {
        let mut bases = std::collections::VecDeque::new();
        let mut next = 0;
        // The extensions are emitted in the order of their base rules.
        // The last protected ranks are exactly the prefix and extensions.
        for (i, &rank) in ranks.iter().enumerate() {
            if rank == 0 {
                continue;
            }
            let label = &self.labels[self.by_rank[rank as usize - 1]];
            match label.what {
                LINKED
                    if items[i]
                        .props
                        .as_ref()
                        .is_some_and(|p| p.get(crate::Key::wire("type")).is_some()) =>
                {
                    bases.push_back(i)
                },
                PREFIX => self.sheets.skipped.note(label.sheet, RULES),
                EXTENSION => {
                    let fields = items[i].props.take().expect("extension");
                    let j = bases.pop_front().expect("linked bar");
                    let base = items[j].props.as_mut().expect("base rule");
                    base.retain(&mut |k, _| k != "type");
                    base.extend(fields);
                },
                _ => {},
            }
        }
        let keep = |rank: &u32| *rank == 0 || !matches!(self.label(*rank).what, PREFIX | EXTENSION);
        items.retain(|_| {
            let take = keep(&ranks[next]);
            next += 1;
            take
        });
        ranks.retain(keep);
    }
}
