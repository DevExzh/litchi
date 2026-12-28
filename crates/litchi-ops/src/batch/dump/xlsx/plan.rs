//! Reduce the worksheet plan only when the scalar projection cannot
//! replay. Keep each positional rule update behind all its dependencies.
use super::{
    EXTENSION, HIDDEN, LINKED, Label, NAMES, Out, PREFIX, RULES, Sheets, TABLES, USED_TABLES,
    blocks, extent, fallback, order, place, trial,
};

pub(super) struct Plan<'a> {
    pub(super) labels: &'a [Label],
    pub(super) by_rank: &'a [usize],
    pub(super) sheets: &'a mut Sheets,
}

impl Plan<'_> {
    pub(super) fn reduce(&mut self, out: &mut Out, mut ranks: Vec<u32>) {
        if !self.attempt(out, &mut ranks) {
            // A merge placed back on an anchor can itself invalidate the
            // grid. Keep a tested prefix, with the dump header always first.
            let mut prefix = (0..out.items.len() as u32).collect();
            trial::settle_with(
                out.format,
                &mut out.items,
                &mut prefix,
                true,
                true,
                &|items, _| order::history(items),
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

    fn attempt(&mut self, out: &mut Out, ranks: &mut Vec<u32>) -> bool {
        trial::settle_with(
            out.format,
            &mut out.items,
            ranks,
            true,
            true,
            &|items, _| order::history(items),
            &mut |items, rank, item| {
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
                        LINKED | PREFIX | EXTENSION => RULES,
                        other => other,
                    };
                    skipped.count_ranked(rank, label.sheet, what, count, &|| place(&item));
                }
            },
        )
    }
}
