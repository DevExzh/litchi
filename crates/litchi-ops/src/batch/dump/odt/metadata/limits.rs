//! Settle optional ODT commands after reserving the existing replay.
use super::{BatchItem, Out, PropValue, Props, SemanticLimits, warn};
use crate::batch::dump::trial;
use crate::format::odt::write::coalesce::{REPLAY_WINDOW, replay_group, starts_outline};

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
    // A contents dump gives settings, marks and the outline one shared
    // trial budget, in that priority order. Ordinary dumps keep their order.
    if let Some(plan) = &mut out.marks.contents {
        plan.settings = Some((at, required));
    } else {
        settle_tail(out, out.items.len(), out.items.len(), Some((at, required)));
    }
}

/// Reserve the body first. Do not replay a long sequence of individual
/// package rewrites just to see if another heading fits. Keep the proven
/// prefix and leave the existing comments and breaks their usual trial.
pub(in crate::batch::dump::odt) fn settle_tail(
    out: &mut Out,
    required: usize,
    outline: usize,
    settings: Option<(usize, usize)>,
) {
    if out.items.len() == required && settings.is_none() {
        return;
    }
    let limit = SemanticLimits::default().max_operations();
    out.items.truncate(limit.max(required));
    let budget = estimate(&mut out.items.iter());
    if budget.prefix == out.items.len() && settings.is_none() {
        return;
    }
    // When the document settings or earlier marks already need checking,
    // include the outline in the same trial, even for a large body.
    let earlier_trial = settings.is_some() || (required < outline && budget.prefix < outline);
    if !earlier_trial && budget.publications > REPLAY_WINDOW {
        out.items.truncate(outline.max(budget.prefix));
        return;
    }
    let keep = required.max(budget.prefix);
    let mut ranks = vec![0; keep];
    let mut removed = None;
    if let Some((at, _)) = settings {
        ranks[at] = 1;
    }
    let first = 1 + u32::from(settings.is_some());
    ranks.extend(first..first + (out.items.len() - keep) as u32);
    trial::settle(
        out.format,
        &mut out.items,
        &mut ranks,
        true,
        &|items, _| retained(items),
        &mut |_, rank, item| {
            if rank == 1 && settings.is_some() {
                removed = Some(item);
            }
        },
    );
    if let (Some(mut item), Some((at, required))) = (removed, settings) {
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

/// The wire item limit counts the declaration. Staging applies within an
/// edit, so charging all the payloads together also covers grouped appends.
fn certainly_fits(items: &[BatchItem<'static>]) -> bool {
    let limits = SemanticLimits::default();
    items.len() <= limits.max_operations()
        && retained(&mut items.iter()) <= limits.max_snapshot_bytes()
}

/// Charge the entire growing package twice per publication, including
/// a separate formatting step on a paragraph or table. Only small,
/// compatible adds join a window in both replay modes.
fn retained(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    estimate(items).bytes
}

#[derive(Default)]
struct Estimate {
    bytes: usize,
    prefix: usize,
    publications: usize,
}

fn estimate(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> Estimate {
    let limits = SemanticLimits::default();
    let mut budget = Estimate::default();
    // The empty package is under 2 KiB. Keep room for the first styles,
    // namespace declarations, archive headers and compression variation.
    const EMPTY: usize = 6144;
    let mut file = EMPTY;
    let mut total = 0usize;
    let mut blank = false;
    let mut replay = false;
    let mut outline = false;
    let mut previous = None;
    let mut window = 0;
    for item in items {
        replay |= item.command == "meta";
        outline = outline || replay && starts_outline(item);
        let group = if outline { replay_group(item) } else { None };
        // A different parent kind can require an isolated add before the
        // next native run. Charge both, also at a best-effort buffer edge.
        if group.is_none() || group != previous || window == REPLAY_WINDOW {
            budget.publications += 1;
            total = total.saturating_add(file.saturating_mul(2));
        }
        window = if group.is_none() {
            0
        } else {
            window % REPLAY_WINDOW + 1
        };
        previous = group;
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
            Some("paragraph") if group.is_some() && count == 1 && props[0].0.as_str() == "text" => {
                32
            },
            Some("paragraph") if group.is_some() => 256 + 64 * count,
            Some("paragraph") => 96 + 64 * count,
            Some("run")
                if matches!(props, [(key, PropValue::Text(text))]
                if key.as_str() == "text" && !text.ends_with(' ') && super::super::literal(text)) =>
            {
                "<text:span></text:span>".len() + 1
            },
            // A run carries its text and may name a shared automatic style.
            Some("run")
                if group.is_some()
                    && (count > 1 || props.first().is_some_and(|(k, _)| k.as_str() != "text")) =>
            {
                256 + 64 * count
            },
            Some("footnote" | "endnote") if group.is_some() => 256 + 96 * count,
            Some("run") => 32 + 48 * count.saturating_sub(1),
            // Both markers and their name, metadata and paragraph. A large
            // field may also hit the XML event or patch limit after escaping.
            // Only a trial can clear it, even in an otherwise tiny document.
            Some("toc" | "heading") if payload > 64 * 1024 => usize::MAX,
            Some("toc") => 6144 + 16 * payload,
            Some("heading") => 64,
            Some("bookmark") if group.is_some() => 64,
            Some("hyperlink") if group.is_some() => 256 + 128 * count.saturating_sub(2),
            Some("comment") if payload > 64 * 1024 => usize::MAX,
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
        let bytes = if group.is_some() || kind == Some("heading") {
            props
                .iter()
                .filter_map(|(_, v)| v.as_text())
                .fold(0usize, |n, text| {
                    let size = if super::super::literal(text) {
                        text.len()
                    } else {
                        text.len().saturating_mul(24)
                    };
                    n.saturating_add(size)
                })
        } else if kind == Some("picture") {
            payload
        } else {
            payload.saturating_add(payload / 4)
        };
        file = file.saturating_add(overhead).saturating_add(bytes);
        budget.bytes = if file > limits.max_staged_bytes() {
            usize::MAX
        } else {
            total.saturating_add(file.saturating_mul(2))
        };
        if budget.bytes <= limits.max_snapshot_bytes() {
            budget.prefix += 1;
        }
    }
    budget
}

#[cfg(test)]
mod tests;
