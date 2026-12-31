//! Excel's worksheet and chart title groups during tab removal.

use super::{Headings, Replacement, Title, optional_usize, optional_value, rewrite_tag};

impl Headings {
    // Excel groups worksheet titles before chart titles independently of tab order.
    // Check the source names as well as both counts before changing either vector.
    pub(super) fn drop_tabs(
        &self,
        titles: &[Title],
        names: &[&str],
        removed: &[usize],
        is_chart: &dyn Fn(usize) -> bool,
        edits: &mut Vec<Replacement>,
    ) -> Option<Vec<usize>> {
        let (start, end, tag) = self.vector.as_ref()?;
        let size = self.variants.len();
        if optional_usize(tag, "size").ok()? != Some(size)
            || optional_value(tag, "baseType").as_deref() != Some("variant")
        {
            return None;
        }
        let mut slots = Vec::with_capacity(removed.len());
        let mut first = 0;
        let mut remaining = size;
        let mut pairs = self.variants.chunks_exact(2);
        for (chart, label) in [(false, "Worksheets"), (true, "Charts")] {
            let mut group = (0..names.len())
                .filter(|&i| is_chart(i) == chart)
                .peekable();
            if group.peek().is_none() {
                continue;
            }
            let pair = pairs.next()?;
            let (start, end, total) = pair[1].count?;
            if pair[0].label.as_deref() != Some(label) {
                return None;
            }
            let previous = first;
            let before = slots.len();
            for i in group {
                if titles[first].text != names[i] {
                    return None;
                }
                if removed.binary_search(&i).is_ok() {
                    slots.push(first);
                }
                first += 1;
            }
            if first - previous != total {
                return None;
            }
            let dropped = slots.len() - before;
            if dropped == total {
                for v in pair {
                    edits.push(Replacement {
                        start: v.start,
                        end: v.end,
                        bytes: Vec::new(),
                    });
                }
                remaining -= 2;
            } else if dropped > 0 {
                edits.push(Replacement {
                    start,
                    end,
                    bytes: (total - dropped).to_string().into_bytes(),
                });
            }
        }
        if remaining != size {
            edits.push(Replacement {
                start: *start,
                end: *end,
                bytes: rewrite_tag(tag, "size", &remaining.to_string()),
            });
        }
        Some(slots)
    }
}
