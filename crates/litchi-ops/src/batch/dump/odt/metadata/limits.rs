//! Settle optional ODT commands after reserving the existing replay.
use super::{BatchItem, Out, PropValue, Props, SemanticLimits, warn};
use crate::BatchMode;
use crate::batch::dump::odt::toc::{Cache, large_comment, room};
use crate::batch::dump::odt::{drawing, group_inlines, grouped_charge};
use crate::batch::dump::trial::{self, Uncertain};
use crate::format::odt::write::coalesce::starts_outline;

pub(super) fn append_settings(out: &mut Out, settings: Props<'static>, root_set: bool) {
    // A history check can have moved body inlines past the document set.
    let mut required = 0;
    let at = if root_set
        && let Some(at) = out
            .items
            .iter()
            .rposition(|item| item.path.as_deref() == Some("/") && item.command == "set")
        && let Some(props) = &mut out.items[at].props
    {
        // Try the same single command that we will publish. Its original
        // assignments are a required prefix even if the extension is refused.
        required = props.len();
        props.extend(settings);
        at
    } else {
        out.set("/", settings);
        out.items.len() - 1
    };
    if out.marks.packs() || fits_with_metadata(out, out.items.len()) {
        return;
    }
    let mut ranks = vec![0; out.items.len()];
    ranks[at] = 1;
    let removed = settle(out, ranks, at);
    if let Some(mut item) = removed {
        if required > 0 {
            if let Some(props) = &mut item.props {
                let mut i = 0;
                props.retain(&mut |_, _| {
                    i += 1;
                    i <= required
                });
            }
            out.items.insert(at, item);
        }
        warn(
            out,
            "dump skipped ODT defaults or page settings to keep the batch within the replay limits",
            Some("docDefaults"),
        );
    }
}

/// Earlier commands, including any document settings that fit, are required.
/// The new suffix is in dependency order. Keep a replayable prefix
/// under the same trial policy as other optional dump content.
pub(in crate::batch::dump::odt) fn settle_tail(out: &mut Out, required: usize) {
    if out.marks.packs() {
        let mut keep = SemanticLimits::default().max_operations();
        // Nothing falls back to a trial when a part of the outline is enough.
        if out.marks.cache == (Cache::Omit { all: false })
            && let Some(large) = out.items.iter().position(large_comment)
        {
            keep = keep.min(large);
        }
        return out.items.truncate(keep.max(required));
    }
    out.items
        .truncate(SemanticLimits::default().max_operations().max(required));
    if out.items.len() == required || fits_with_metadata(out, required) {
        return;
    }
    // Here every command has its own best-effort snapshot. Atomic
    // publication only combines these edits. Oversized fields still
    // need the writer's grouped XML checks in both modes.
    if !out.marks.atomic_only
        && !out.items.iter().any(starts_outline)
        && retained(&mut out.items.iter()) != usize::MAX
    {
        if let Some(end) = trial::odt_prefix(&out.items, required) {
            return out.items.truncate(end);
        }
        out.marks.atomic_only = true;
    }
    let mut ranks = vec![0; required];
    ranks.extend(1..=(out.items.len() - required) as u32);
    settle(out, ranks, required);
}

/// Try the optional commands, which start at `first` and have the ranks from 1
/// on, and return the first one that was left out.
///
/// In best effort, the text beside an index shares publications and leaves
/// some room, but far too little when each command would need its own. The
/// optional commands do need their own, so most of them would go to keep that
/// mode. Give it up then, as for a text that never shares. Finding that out
/// takes a replay, so do it first only if many commands depend on it.
fn settle(out: &mut Out, mut ranks: Vec<u32>, first: usize) -> Option<BatchItem<'static>> {
    const FEW: usize = 8;
    let optional = ranks.iter().filter(|rank| **rank != 0).count();
    let many = optional + out.marks.waiting() > FEW;
    if many {
        give_up_best_effort(out, &ranks);
    }
    loop {
        let near = Uncertain {
            atomic: true,
            best_effort: !out.marks.atomic_only,
        };
        let mut removed = Vec::new();
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            &|items, _| retained(items),
            &mut |_, rank, item| removed.push((rank, item)),
        );
        removed.sort_unstable_by_key(|(rank, _)| *rank);
        if removed.is_empty() || many || out.marks.atomic_only || !give_up_best_effort(out, &ranks)
        {
            return removed.into_iter().next().map(|(_, item)| item);
        }
        for (rank, item) in removed {
            let at = first + rank as usize - 1;
            out.items.insert(at, item);
            ranks.insert(at, rank);
        }
    }
}

/// Give up best effort if the required commands do not fit it with a
/// publication for each. Returns whether that is so.
fn give_up_best_effort(out: &mut Out, ranks: &[u32]) -> bool {
    let required = ranks.iter().filter(|rank| **rank == 0).count();
    if !out.marks.atomic_only
        && required < SemanticLimits::default().max_operations()
        && out.items.iter().any(starts_outline)
    {
        let blank = crate::create(out.format);
        // Only a declaration in front lets commands share a publication.
        let required = out.items.iter().zip(ranks).skip(1);
        let required = required.filter(|(_, rank)| **rank == 0);
        out.marks.atomic_only = blank.is_ok_and(|blank| {
            blank
                .batch(required.map(|(item, _)| item), BatchMode::BestEffort)
                .is_err()
        });
    }
    out.marks.atomic_only
}

// Only move body text when the complete sequence then fits. Comments
// and breaks already follow the runs they address, and stay behind them.
fn fits_with_metadata(out: &mut Out, required: usize) -> bool {
    let limits = SemanticLimits::default();
    if out.items.len() > limits.max_operations() {
        return false;
    }
    let mut estimate = Estimate::default();
    // The sketch charges the current order. Only contiguous appends
    // after an outline trigger can share a best-effort publication.
    if estimate.required(&out.items) {
        return true;
    }
    if estimate.total == usize::MAX || drawing::gives_way(out) {
        return false;
    }
    let (body, tail) = out.items.split_at(required);
    if grouped_charge(body, tail) <= limits.max_snapshot_bytes() {
        let tail = out.items.split_off(required);
        group_inlines(out, 1);
        out.items.extend(tail);
        return true;
    }
    false
}

#[cfg(test)]
/// The wire item limit counts the declaration. Staging applies within an
/// edit, so charging all the payloads together also covers grouped appends.
pub(in crate::batch::dump::odt) fn certainly_fits(items: &[BatchItem<'static>]) -> bool {
    let limits = SemanticLimits::default();
    items.len() <= limits.max_operations()
        && retained(&mut items.iter()) <= limits.max_snapshot_bytes()
}

/// Whether the estimates let a replay take the commands in both modes.
pub(in crate::batch::dump::odt) fn fits<'a>(
    items: impl Iterator<Item = &'a BatchItem<'static>> + Clone,
) -> bool {
    let limit = SemanticLimits::default().max_snapshot_bytes();
    retained(&mut items.clone()) <= limit || room::charge(items) <= limit
}

/// Allow for the entire compressed package before and after each command.
/// This also covers a separate formatting step on a paragraph or table.
/// Best effort can keep a snapshot for every run, including the images
/// already written. Only a real replay can decide to omit anything.
fn retained(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    charge(&mut Estimate::default(), items)
}

#[derive(Clone, Copy, Default)]
pub(in crate::batch::dump::odt) struct Estimate {
    file: usize,
    total: usize,
}

impl Estimate {
    /// Repeated styles and table markup compress well. If the uncompressed
    /// estimate leaves no space, use the outline's package estimate once
    /// for the required prefix. Keep the full byte count for future edits.
    pub(in crate::batch::dump::odt) fn required(&mut self, items: &[BatchItem<'static>]) -> bool {
        let limits = SemanticLimits::default();
        let retained = charge(self, &mut items.iter());
        if retained <= limits.max_snapshot_bytes() {
            return true;
        }
        if retained == usize::MAX {
            self.total = retained;
            return false;
        }
        self.total = room::charge(items);
        self.total <= limits.max_snapshot_bytes()
    }

    /// Accept the entire addition or leave the preceding estimate intact.
    pub(in crate::batch::dump::odt) fn take(&mut self, items: &[BatchItem<'static>]) -> bool {
        let mut next = *self;
        if charge(&mut next, &mut items.iter()) > SemanticLimits::default().max_snapshot_bytes() {
            return false;
        }
        *self = next;
        true
    }

    /// Keep space for later section boundaries and short text, which each
    /// require at least two publications. Still charge their actual sizes
    /// as they arrive.
    pub(in crate::batch::dump::odt) fn reserves(self, later: usize) -> bool {
        let bytes = self.file.saturating_add(later.saturating_mul(768));
        self.total
            .saturating_add(bytes.saturating_mul(later.saturating_mul(4)))
            <= SemanticLimits::default().max_snapshot_bytes()
    }
}

fn charge(estimate: &mut Estimate, items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    // The empty package is under 2 KiB. Keep room for the first styles,
    // namespace declarations, archive headers and compression variation.
    const EMPTY: usize = 6144;
    let mut file = estimate.file.max(EMPTY);
    let mut total = estimate.total;
    let mut blank = false;
    let mut group = 0;
    for item in items {
        let kind = item.kind.as_deref();
        let props = item.props.as_ref().map_or(&[][..], Props::as_slice);
        let (mut rows, mut cols) = (0usize, 0usize);
        let mut payload = 0usize;
        for (key, value) in props {
            let bytes = match (key.as_str(), value) {
                ("rows", PropValue::Int(n)) => {
                    rows = *n as usize;
                    0
                },
                ("cols", PropValue::Int(n)) => {
                    cols = *n as usize;
                    0
                },
                (_, PropValue::List(v)) => v.iter().map(String::len).sum(),
                _ => value.as_text().map_or(0, str::len),
            };
            payload = payload.saturating_add(bytes);
        }
        let count = props.len();
        let empty = kind == Some("paragraph") && count == 0;
        let overhead = match kind {
            // Consecutive empty paragraphs repeat the same short XML tag.
            Some("paragraph") if empty && blank => 1,
            // The blank ODT uses the fixed text prefix. An unstyled
            // paragraph and a literal run need only their enclosing tags.
            // Charge even repeated tags in full, plus one byte for packing.
            // This covers publishing every run separately as well as groups.
            Some("paragraph") if empty => "<text:p></text:p>".len() + 1,
            Some("paragraph") => 96 + 64 * count,
            Some("run")
                if matches!(props, [(key, PropValue::Text(text))]
                if key.as_str() == "text" && !text.ends_with(' ') && super::super::literal(text)) =>
            {
                "<text:span></text:span>".len() + 1
            },
            // A run carries its text and may name a shared automatic style.
            Some("run") => 32 + 48 * count.saturating_sub(1),
            // Both markers and their name, metadata and paragraph. A large
            // field may also hit the XML event or patch limit after escaping.
            // Only a trial can clear it, even in an otherwise tiny document.
            Some("comment") if payload > 64 * 1024 => return usize::MAX,
            Some("comment") => 160 + 48 * count,
            // A typed value adds a cell style, a number style and escaped attributes.
            None if props.iter().any(|(k, _)| k.as_str() == "value") => {
                1024 + payload.saturating_mul(6)
            },
            // A standalone break set creates a derived paragraph style.
            None if matches!(props, [(key, _)] if matches!(key.as_str(), "breakBefore" | "breakAfter")) => {
                256
            },
            // The wire payload already includes the base64 expansion.
            Some("picture") => 1024 + 96 * count,
            Some("table") => rows
                .saturating_mul(cols.saturating_mul(80).saturating_add(64))
                .saturating_add(512),
            _ => 384 + 96 * count,
        };
        blank = empty;
        // Extra room for escaped text. Pictures are already charged above
        // their stored length and reuse contributes only a member path.
        let bytes = if kind == Some("picture") {
            payload
        } else {
            payload.saturating_add(payload / 4)
        };
        file = file.saturating_add(overhead).saturating_add(bytes);
        // Replay batches consecutive typed cells in both modes. Charge
        // each completed group and the final partial group once.
        if kind.is_none() && props.iter().any(|(key, _)| key.as_str() == "value") {
            group += 1;
            if group < crate::format::odt::write::coalesce::VALUE_GROUP {
                continue;
            }
        } else if group != 0 {
            total = total.saturating_add(file.saturating_mul(2));
        }
        group = 0;
        total = total.saturating_add(file.saturating_mul(2));
    }
    if group != 0 {
        total = total.saturating_add(file.saturating_mul(2));
    }
    *estimate = Estimate { file, total };
    if file > SemanticLimits::default().max_staged_bytes() {
        usize::MAX
    } else {
        total
    }
}

#[cfg(test)]
mod tests;
