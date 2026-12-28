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
    let mut content = super::content::Content::default();
    project(out, root, None, &mut content)?;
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
    if content.inherited
        && (near
            || out.items.len() + content.items.len() > limits.max_operations()
            || bound(&out.items) > limits.max_snapshot_bytes())
    {
        out.items.truncate(header);
        out.warnings.truncate(warnings);
        content = super::content::Content::default();
        content.skip_inherited = true;
        project(out, root, None, &mut content)?;
    }
    let count = out.items.len();
    if !near {
        content.settle(out, weigh, count, false);
        return root.file().check_source();
    }
    if count <= limits.max_operations() {
        let has_tail = !content.items.is_empty();
        if content.settle(out, weigh, header, true) {
            return root.file().check_source();
        }
        if has_tail {
            // The joint trial may have exhausted its work budget. Give the
            // drawing list exactly the opportunity it had on its own.
            out.items.truncate(header);
            let before = out.warnings.len();
            let mut drawings = super::content::Content::default();
            drawings.skip_inherited = true;
            project(out, root, None, &mut drawings)?;
            out.warnings.truncate(before);
            if super::content::Content::default().settle(out, weigh, header, true) {
                return root.file().check_source();
            }
        }
    }
    out.items.truncate(header);
    out.warnings.truncate(warnings);
    let mut fallback = Fallback::default();
    content = super::content::Content::default();
    project(out, root, Some(&mut fallback), &mut content)?;
    fallback.settle(out, weigh);
    content.settle(out, weigh, out.items.len(), true);
    root.file().check_source()
}

// The new package is a small fixed template. Charge uncompressed XML, including
// escaping, namespace declarations, style markup and ZIP overhead. Consecutive
// plain boxes on a page publish at most twice (the first opens an empty page).
// Count every other command separately, as best effort may do.
pub(super) fn bound(items: &[BatchItem<'static>]) -> usize {
    let mut package = 16_384usize;
    let mut retained = 0usize;
    let mut previous = None;
    for item in items {
        let mut plain = item.kind.as_deref() == Some("shape");
        let mut size = 0;
        if let Some(props) = &item.props {
            for (key, v) in props.iter() {
                plain &= matches!(
                    key.as_str(),
                    "x" | "y" | "width" | "height" | "text" | "name"
                );
                if let Some(text) = v.as_text() {
                    size += text.len() * 24;
                }
            }
            if !plain {
                size += 256 * props.len();
            }
        }
        let run = plain.then_some(item.parent.as_deref());
        if previous.is_some() && previous != run {
            retained += 2 * package;
        }
        package += size + if plain { 512 } else { 4096 };
        if package > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES {
            return usize::MAX;
        }
        if run.is_none() || run != previous {
            retained += 2 * package;
        }
        previous = run;
    }
    retained + 2 * package
}

#[cfg(test)]
#[test]
fn plain_drawing_runs_and_notes_stay_below_the_replay_bound() {
    use crate::{BatchMode, create, open_bytes};
    let blank = create(litchi_core::FileFormat::Odp).unwrap();
    let frame = r#"<draw:frame svg:x="1cm" svg:y="1cm" svg:width="6cm" svg:height="4cm"><draw:text-box><text:p>Story</text:p></draw:text-box></draw:frame>"#;
    for (n, extra) in [
        (
            700,
            r#"<p:notes><draw:frame p:class="notes"><draw:text-box><text:p>Speak</text:p></draw:text-box></draw:frame></p:notes>"#,
        ),
        (
            700,
            r#"<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Lee</dc:creator><text:p>Read</text:p></office:annotation>"#,
        ),
    ] {
        let source = format!(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.presentation" office:version="1.3"><office:body><office:presentation><draw:page draw:name="page1">{}{extra}</draw:page></office:presentation></office:body></office:document>"#,
            frame.repeat(n)
        );
        let file = open_bytes(source.into_bytes()).unwrap();
        trial::REPLAYS.set(0);
        let dump = file.dump().unwrap();
        assert_eq!(dump.items().len(), n + 2);
        assert_eq!(trial::REPLAYS.get(), 0);
        let upper = bound(dump.items());
        assert!(upper < SemanticLimits::default().max_snapshot_bytes());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = blank.batch(dump.items(), mode).unwrap();
            assert!(upper >= batch.diagnostics().snapshot_bytes());
        }
    }
}
