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

// Best effort can retain a package on both sides of every item, including
// all the text and other resources added on earlier slides. Use a coarse
// weight solely to trigger and guide trial replay, never as a cutoff.
fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let mut bytes = 4096usize;
    let mut retained = 0usize;
    for item in items {
        let Some(props) = item.props.as_ref() else {
            continue;
        };
        let payload = props
            .iter()
            .filter_map(|(_, v)| v.as_text())
            .map(str::len)
            .sum::<usize>();
        bytes = bytes.saturating_add(payload.saturating_mul(2) + 512 + 32 * props.len());
        retained = retained.saturating_add(bytes.saturating_mul(2));
    }
    retained
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>) -> Result<()> {
    let mut optional = Vec::new();
    let header = out.items.len();
    let warnings = out.warnings.len();
    project(out, root, Layer::Groups, &mut optional)?;
    let limits = SemanticLimits::default();
    let near = out.items.len() > limits.max_operations()
        || history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4
        || out
            .items
            .iter()
            .flat_map(|item| item.props.iter())
            .flat_map(|p| p.iter())
            .any(|(_, value)| value.as_text().is_some_and(|s| s.len() >= 1024 * 1024));
    if !near {
        return Ok(());
    }
    let mut layer = Layer::Lines;
    if !optional.is_empty() {
        // Each group operation follows every member it uses. Removing any
        // member changes the positions of later connector targets. Never
        // return that intermediate list: project the parent level again.
        let mut ranks = vec![0; out.items.len()];
        for (i, slot) in optional.drain(..).enumerate() {
            ranks[slot] = i as u32 + 1;
        }
        let mut omitted = false;
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            &history,
            &mut |_, _, _| omitted = true,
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
        project(out, root, layer, &mut optional)?;
        if layer == Layer::Base {
            // A very long deck can exceed even the original projection.
            // Use actual replay to retain the longest valid prefix.
            out.items.truncate(limits.max_operations());
            if !trial::accepts(out.format, &out.items, false) {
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
        layer = if layer == Layer::Lines {
            Layer::Fills
        } else {
            Layer::Base
        };
    }
    warn(out, "grouping or formatting beyond replay limits", "/");
    root.file().check_source()
}
