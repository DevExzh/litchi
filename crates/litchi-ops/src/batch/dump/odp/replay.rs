//! A full projection is indivisible. When it cannot be published, rebuild
//! the original command list and let trial replay decide which additions fit.
use super::super::{BatchItem, trial};
use super::{Fallback, Node, Out, Result, project};
use crate::transaction::SemanticLimits;

// Both modes share consecutive compatible additions. The first add
// can expand the page, then the remaining run keeps one more pair of
// snapshots. Include the accumulated payload again at each new edit.
// This weight only triggers trials and guides settle's search.
fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let mut bytes = 4096usize;
    let mut retained = 0usize;
    let mut previous = None;
    let mut first_member = usize::MAX;
    for item in items {
        let run = match item.kind.as_deref() {
            Some(kind @ ("shape" | "connector" | "group")) => Some((kind, item.parent.as_deref())),
            _ => None,
        };
        // Overlapping member ranges start a new depth. The preceding
        // groups must be visible before these positions can resolve.
        if matches!(run, Some(("group", _)))
            && let Some(members) = item
                .props
                .as_ref()
                .and_then(|p| p.get(crate::Key::wire("shapes")))
                .and_then(|v| v.as_text())
        {
            let mut parts = members.split(',');
            let first = parts.next().and_then(|n| n.parse().ok()).unwrap_or(0);
            let last = parts
                .next_back()
                .and_then(|n| n.parse().ok())
                .unwrap_or(first);
            if previous == run && last >= first_member {
                retained = retained.saturating_add(bytes.saturating_mul(4));
            }
            first_member = first;
        }
        if previous.is_some() && previous != run {
            retained = retained.saturating_add(bytes.saturating_mul(2));
        }
        let mut charge = 512;
        if let Some(props) = &item.props {
            charge += 32 * props.len();
            for (_, value) in props.iter() {
                if let Some(text) = value.as_text() {
                    charge = charge.saturating_add(text.len().saturating_mul(2));
                }
            }
        }
        bytes = bytes.saturating_add(charge);
        if run.is_none() || previous != run {
            retained = retained.saturating_add(bytes.saturating_mul(2));
        }
        previous = run;
    }
    retained.saturating_add(bytes.saturating_mul(2))
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>) -> Result<()> {
    let header = out.items.len();
    let warnings = out.warnings.len();
    project(out, root, None)?;
    let limits = SemanticLimits::default();
    let near = out.items.len() >= limits.max_operations()
        || history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4
        || out
            .items
            .iter()
            .flat_map(|item| item.props.iter())
            .flat_map(|p| p.iter())
            .filter_map(|(_, v)| v.as_text())
            .map(str::len)
            .sum::<usize>()
            >= 1_000_000;
    // Both batch modes coalesce these drawing runs. A partial initial
    // projection is unusable because removing a drawing shifts references.
    let weigh: trial::Weigh<'_> = &|items, _| history(items);
    if !near {
        return Ok(());
    }
    let count = out.items.len();
    if count <= limits.max_operations() {
        let mut ranks = vec![0; header];
        ranks.extend(1..=(count - header) as u32);
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            true,
            weigh,
            &mut |_, _, _| {},
        );
        if out.items.len() == count {
            return root.file().check_source();
        }
    }
    out.items.truncate(header);
    out.warnings.truncate(warnings);
    let mut fallback = Fallback::default();
    project(out, root, Some(&mut fallback))?;
    fallback.settle(out, weigh);
    root.file().check_source()
}
