//! Settle optional ODT commands after reserving the existing replay.
use super::{BatchItem, Out, PropValue, Props, SemanticLimits, warn};
use crate::batch::dump::trial;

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
    if certainly_fits(&out.items) {
        return;
    }
    let mut ranks = vec![0; out.items.len()];
    ranks[at] = 1;
    let mut removed = None;
    trial::settle(
        out.format,
        &mut out.items,
        &mut ranks,
        true,
        &|items, _| retained(items),
        &mut |_, _, item| removed = Some(item),
    );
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
    if certainly_fits(&out.items) {
        return;
    }
    let mut ranks = vec![0; required];
    ranks.extend(1..=(out.items.len() - required) as u32);
    trial::settle(
        out.format,
        &mut out.items,
        &mut ranks,
        true,
        &|items, _| retained(items),
        &mut |_, _, _| {},
    );
}

/// The wire item limit counts the declaration. Staging applies within an
/// edit, so charging all the payloads together also covers grouped appends.
fn certainly_fits(items: &[BatchItem<'static>]) -> bool {
    let limits = SemanticLimits::default();
    items.len() <= limits.max_operations()
        && retained(&mut items.iter()) <= limits.max_snapshot_bytes()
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
    blank: bool,
}

impl Estimate {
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
    let Estimate {
        mut file,
        mut total,
        mut blank,
    } = *estimate;
    file = file.max(EMPTY);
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
        total = total.saturating_add(file.saturating_mul(2));
    }
    *estimate = Estimate { file, total, blank };
    if file > SemanticLimits::default().max_staged_bytes() {
        usize::MAX
    } else {
        total
    }
}

#[cfg(test)]
mod tests;
