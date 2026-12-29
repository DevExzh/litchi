//! Merged labels and remaining history for pivot reports.
use super::{Key, Out, Props, SemanticLimits, Sheets, history, trial};

impl Sheets {
    /// Leave out the merged ranges that the added pivots make themselves.
    #[cold]
    pub(in crate::batch::dump) fn omit_pivot_merges(
        &mut self,
        pivots: &[(usize, litchi_xlsx::Rect)],
    ) {
        if pivots.is_empty() {
            return;
        }
        self.items.retain_mut(|item| {
            pivots
                .iter()
                .find(|(sheet, _)| *sheet == item.index)
                .is_none_or(|(_, area)| keep_merges(&mut item.props, *area))
        });
    }
}

/// A report add makes its own merged labels.
pub(in crate::batch::dump) fn keep_merges(
    props: &mut Props<'static>,
    area: litchi_xlsx::Rect,
) -> bool {
    let Some(list) = props
        .get(Key::wire("merge"))
        .and_then(crate::PropValue::as_text)
    else {
        return true;
    };
    let rest = list
        .split(',')
        .filter(|r| !litchi_xlsx::Rect::from_a1(r).is_ok_and(|r| area.contains(r.start())))
        .collect::<Vec<_>>()
        .join(",");
    if rest.is_empty() {
        return false;
    }
    *props = Props::new().with(Key::wire("merge"), rest);
    true
}

/// Space left by the accepted worksheet plan in both modes.
pub(in crate::batch::dump) struct Room {
    pub(super) book: usize,
    pub(super) free: usize,
}

impl Room {
    pub(in crate::batch::dump) fn fits(&self, count: usize, growth: usize, locks: usize) -> bool {
        // A report retains both endpoints and the old and new images
        // of the parts it writes. Include the later protection edits.
        let largest = self.book.saturating_add(count.saturating_mul(growth));
        8usize.saturating_mul(largest).saturating_mul(count + locks) <= self.free
    }
}

/// Reports replace output cells, merges and names together. Retain the
/// whole replacement or restore the exact worksheet plan. The shared
/// history check tries each uncertain mode at most once.
pub(in crate::batch::dump) fn keep_reports(out: &Out, growth: usize) -> bool {
    out.items.len() <= SemanticLimits::default().max_operations()
        && history::with_reports(&out.items, growth).check(out) == Some(trial::Modes::Both)
}
