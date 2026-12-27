//! Keep the original text and attachment targets ahead of optional paint
//! and groups. Only actual trial replays decide what fits.
use super::super::{BatchItem, trial};
use super::{Node, Out, Result, project, warn};
use crate::transaction::SemanticLimits;

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Layer {
    Base,
    Fills,
    Lines,
    Groups,
}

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
    let mut optional = Vec::new();
    let header = out.items.len();
    let warnings = out.warnings.len();
    let mut layers = vec![Layer::Groups; root.scene().pages().len()];
    project(out, root, &layers, &mut optional)?;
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
    if !near {
        return Ok(());
    }
    let mut layer = Layer::Groups;
    if !optional.is_empty() {
        // Each group operation follows every member it uses. Removing any
        // member changes the positions of later connector targets. Never
        // return that intermediate list: project the parent level again.
        let mut ranks = vec![0; out.items.len()];
        for (i, &(slot, _)) in optional.iter().enumerate() {
            ranks[slot] = i as u32 + 1;
        }
        let mut omitted = false;
        let trial_needed = out.items.len() <= limits.max_operations();
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            trial_needed,
            &history,
            &mut |_, rank, _| {
                // Only the slide that lost a dependent item needs a new
                // projection. No other slide's references depend on it.
                layers[optional[rank as usize - 1].1] = Layer::Lines;
                omitted = true;
            },
        );
        if !omitted {
            return root.file().check_source();
        }
    } else {
        if trial::accepts(out.format, &out.items, true) {
            return root.file().check_source();
        }
        layer = Layer::Fills;
    }

    // Properties of an add share its position and its edit. Retry the
    // equivalent lower rank in place rather than manufacturing set items.
    loop {
        out.items.truncate(header);
        out.warnings.truncate(warnings);
        optional.clear();
        if layer != Layer::Groups {
            layers.fill(layer);
        }
        project(out, root, &layers, &mut optional)?;
        if layer == Layer::Base {
            // A very long deck can exceed even the original projection.
            // Use actual replay to retain the longest valid prefix.
            let mut truncated = out.items.len() > limits.max_operations();
            out.items.truncate(limits.max_operations());
            if !trial::accepts(out.format, &out.items, true)
                && !trial::accepts(out.format, &out.items, false)
            {
                let (mut keep, mut end) = (header, out.items.len());
                while keep + 1 < end {
                    let mid = keep.midpoint(end);
                    if trial::accepts(out.format, &out.items[..mid], false) {
                        keep = mid;
                    } else {
                        end = mid;
                    }
                }
                out.items.truncate(keep);
                truncated = true;
            }
            if truncated {
                warn(
                    out,
                    "remaining drawings and slides beyond replay limits",
                    "/",
                );
                return root.file().check_source();
            }
            break;
        }
        if trial::accepts(out.format, &out.items, true) {
            break;
        }
        layer = match layer {
            Layer::Groups => Layer::Lines,
            Layer::Lines => Layer::Fills,
            _ => Layer::Base,
        };
    }
    root.file().check_source()
}
