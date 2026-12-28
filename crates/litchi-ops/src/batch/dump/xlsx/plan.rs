//! Reduce only when neither scalar mode works. A retry uses the entire
//! original sequence, including the items rejected by the first trial.
use super::{
    BatchItem, EXTENSION, HIDDEN, LINKED, Label, NAMES, Out, PREFIX, RULES, Sheets, TABLES,
    USED_TABLES, blocks, extent, order, place, trial,
};

pub(super) struct Plan<'a> {
    pub(super) labels: &'a [Label],
    pub(super) by_rank: &'a [usize],
    pub(super) sheets: &'a mut Sheets,
}

impl Plan<'_> {
    pub(super) fn reduce(&mut self, out: &mut Out, mut ranks: Vec<u32>) {
        let original = ranks.clone();
        let mut dropped = Vec::new();
        let fits = trial::settle_with(
            out.format,
            &mut out.items,
            &mut ranks,
            true,
            true,
            &|items, _| order::history(items),
            &mut |_, rank, item| dropped.push((rank, item)),
        );
        if fits && out.items.len() > 1 {
            for (rank, item) in dropped {
                self.omit(rank, rank, &item);
            }
            return;
        }

        // Move the discarded commands back to their original positions
        // without copying the contents of any block. Defer all diagnostics
        // until we know which candidate will actually be written.
        let mut positions = vec![0; self.by_rank.len() + 1];
        for (i, (rank, _)) in dropped.iter().enumerate() {
            positions[*rank as usize] = i;
        }
        let mut kept = std::mem::take(&mut out.items).into_iter();
        out.items = original
            .iter()
            .map(|&rank| {
                if rank == 0 {
                    kept.next().expect("required command")
                } else {
                    std::mem::take(&mut dropped[positions[rank as usize]].1)
                }
            })
            .collect();
        let mut prefix = (0..out.items.len() as u32).collect();
        trial::settle_with(
            out.format,
            &mut out.items,
            &mut prefix,
            true,
            true,
            &|items, _| order::history(items),
            &mut |_, index, item| self.omit(index, original[index as usize], &item),
        );
    }

    fn omit(&mut self, order: u32, rank: u32, item: &BatchItem<'_>) {
        let (sheet, what) = if let Some(rank) = rank.checked_sub(1) {
            let label = &self.labels[self.by_rank[rank as usize]];
            self.sheets.unnamed.extend(label.name);
            let what = match label.what {
                USED_TABLES => TABLES,
                HIDDEN => NAMES,
                LINKED | PREFIX | EXTENSION => RULES,
                other => other,
            };
            (label.sheet, what)
        } else {
            let path = item.path.as_deref().or(item.parent.as_deref());
            (
                path.and_then(super::sheet_number).unwrap_or(0),
                super::unlabelled(item),
            )
        };
        let count = if item.kind.as_deref() == Some("cells") {
            blocks::count(item)
        } else {
            extent(item)
        };
        self.sheets
            .skipped
            .count_ranked(order, sheet, what, count, &|| place(item));
    }
}

#[cfg(test)]
#[test]
fn prefix_retries_the_original_cells_and_reports_only_the_failed_tail() {
    use crate::{Key, Props};
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.items.push(super::super::meta());
    out.set("/sheet[1]/A1", Props::new().with(Key::wire("value"), 1));
    out.set("/sheet[9]/A1", Props::new().with(Key::wire("value"), 2));
    let mut sheets = Sheets::default();
    let mut plan = Plan {
        labels: &[Label {
            sheet: 1,
            what: "cells",
            name: None,
        }],
        by_rank: &[0],
        sheets: &mut sheets,
    };
    trial::REPLAYS.set(0);
    plan.reduce(&mut out, vec![0, 1, 0]);
    assert!(trial::REPLAYS.get() <= 24);
    sheets.skipped.emit(&mut out);
    assert_eq!(out.items.len(), 2);
    assert_eq!(out.items[1].path.as_deref(), Some("/sheet[1]/A1"));
    assert_eq!(out.warnings.len(), 1);
    assert!(out.warnings[0].message().contains("/sheet[9]/A1"));
}
