//! What a DOC dump leaves out near the limits of its replay.
//!
//! The extra paragraph settings go first and the sections next. The text
//! behind a break has a command of its own, and without the break it belongs
//! to the command that adds the paragraph. So a dump with fewer sections is
//! read from the document again, which keeps every text at its place.
//!
//! An upper bound of what the replay retains only shows that a dump fits.
//! What does not fit, and in which mode, is left to trying it.
use super::super::{BatchItem, Dump, trial};
use super::{Code, Error, FileFormat, PropValue, Props, SemanticLimits, paragraphs};
use crate::error::Result;
use std::collections::BTreeSet;

/// Return `dump`, or what fits of it. `again` reads the document again with
/// the first sections only.
pub(in crate::batch::dump) fn settle(
    mut dump: Dump,
    again: &dyn Fn(usize) -> Result<Dump>,
) -> Result<Dump> {
    if certainly_fits(&dump.items) {
        return Ok(dump);
    }
    let sections = breaks(&dump.items);
    if sections == 0 {
        fit(&mut dump, false);
        return Ok(dump);
    }
    // The dump has to replay in each mode in which it does without the
    // sections and the extra settings.
    let mut plain = again(0)?;
    let required = plain.items.iter().filter(|i| !paragraphs::is_extra(i));
    let required: Vec<_> = required.cloned().collect();
    let least = required.len();
    let both = replays_in_both_modes(required);
    let Some(left) = fit(&mut dump, both) else {
        return Ok(dump);
    };
    // A section takes a command for its break and one for the text behind it.
    let keep = left.saturating_sub(least) / 2;
    for keep in [keep, keep / 2] {
        if (1..sections).contains(&keep) {
            let mut fewer = again(keep)?;
            if fit(&mut fewer, both).is_none() {
                return Ok(fewer);
            }
        }
    }
    fit(&mut plain, false);
    Ok(plain)
}

/// Try the items once in each mode.
fn replays_in_both_modes(mut items: Vec<BatchItem<'static>>) -> bool {
    let count = items.len();
    // Best effort counts only if the required items replay in it, and the
    // first item alone does. After a refusal, only that item has a place in
    // this measure, so nothing is tried a second time.
    let mut ranks: Vec<u32> = (0..).take(count).collect();
    trial::settle(
        FileFormat::Doc,
        &mut items,
        &mut ranks,
        true,
        &|items, replay| if replay.stopped { 1 } else { items.count() },
        &mut |_, _, _| (),
    );
    items.len() == count
}

fn is_break(item: &BatchItem<'_>) -> bool {
    item.kind.as_deref() == Some("section")
}

fn breaks(items: &[BatchItem<'_>]) -> usize {
    items.iter().filter(|item| is_break(item)).count()
}

/// Leave out the extra paragraph settings that do not fit. If more has to go,
/// return how many commands fit; `dump` is then of no use. With `both`, the
/// replay has to succeed in both modes, whatever else it needs.
fn fit(dump: &mut Dump, both: bool) -> Option<usize> {
    let mut ranks = vec![0; dump.items.len()];
    // The text and its marks, the sections with their stories, the extras.
    let mut parts = [Vec::new(), Vec::new(), Vec::new()];
    let mut later = false;
    for (at, item) in dump.items.iter().enumerate().skip(1) {
        let parent = item.parent.as_deref().unwrap_or_default();
        let place = item.path.as_deref().unwrap_or(parent);
        let section = place.starts_with("/section[");
        if matches!(item.kind.as_deref(), Some("header" | "footer")) {
            later = section && place != "/section[1]";
        }
        let story = place.starts_with("/header[") || place.starts_with("/footer[");
        let part = if paragraphs::is_extra(item) {
            2
        } else {
            usize::from(is_break(item) || section || later && story)
        };
        parts[part].push(at);
    }
    let [text, sections, extras] = parts;
    let text = if both { text } else { Vec::new() };
    let needed = text.len() + sections.len();
    let order = text.into_iter().chain(sections).chain(extras);
    for (rank, at) in (1..).zip(order) {
        ranks[at] = rank;
    }
    let (mut lost, mut skipped) = (false, false);
    trial::settle(
        FileFormat::Doc,
        &mut dump.items,
        &mut ranks,
        true,
        &|items, _| retained(items),
        &mut |_, rank, _| {
            lost |= rank as usize <= needed;
            skipped = true;
        },
    );
    if lost {
        return Some(dump.items.len());
    }
    if skipped {
        let message = "dump skipped extra DOC paragraph formatting and marks to keep replay within its limits";
        dump.warnings
            .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
    }
    None
}

/// Whether no limit of a replay can refuse the items in either mode.
pub(super) fn certainly_fits(items: &[BatchItem<'static>]) -> bool {
    let limits = SemanticLimits::default();
    // One command can address many paragraphs, for each of its settings.
    let assigned = |item: &BatchItem<'_>| targets(item) * item.props.as_ref().map_or(1, Props::len);
    retained(&mut items.iter()) <= limits.max_snapshot_bytes()
        && items.iter().map(assigned).sum::<usize>() <= limits.max_operations()
        && items.iter().map(text).sum::<usize>() <= limits.max_staged_bytes()
}

/// Base growth charged for an ungrouped body edit.
pub(super) const BODY_EDIT_BYTES: usize = 6_000;

/// An upper bound of what a replay of the items retains.
///
/// Every edit keeps the file before and after it. In best effort each command
/// is an edit, except that style commands in a row are one, and so are list
/// commands. As one step, more commands share an edit, which retains less.
///
/// An edit writes the tables again that list the formatting of the text, so
/// what it adds rises with the number of paragraphs. The table of the fonts is
/// written again for each name that it does not have yet.
pub(super) fn retained(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let (mut file, mut all) = (64_000_usize, 0_usize);
    let (mut paragraphs, mut last) = (1, None);
    // The table of a new document takes 76 bytes.
    let (mut names, mut fonts) = (BTreeSet::new(), 76_usize);
    for item in items {
        fonts = fonts.saturating_add(item.doc_fonts.as_deref().map_or(0, str::len));
        let shared = if item.doc_style_change().is_some() {
            Some("styles")
        } else {
            item.doc_list_change().map(|_| "lists")
        };
        let mut grown = text(item)
            + if shared.is_some() {
                2_500
            } else {
                BODY_EDIT_BYTES + 40 * paragraphs + 500 * targets(item)
            };
        if item.kind.as_deref() == Some("table") {
            // A delimiter for every cell after the first and one row mark
            // per row. Reserve a whole formatting page per mark.
            let data = item
                .props
                .as_ref()
                .and_then(|p| p.get(crate::Key::wire("data")))
                .and_then(PropValue::as_text)
                .unwrap_or_default();
            let marks = 2 + data.matches([',', ';']).count() + data.matches(';').count();
            paragraphs += marks;
            grown = grown.saturating_add(marks.saturating_mul(512));
        }
        for name in font_names(item) {
            if names.insert(name) {
                fonts = fonts.saturating_add(42 + 2 * name.len());
                grown = grown.saturating_add(fonts);
            }
        }
        file = file.saturating_add(grown);
        let joins = shared.is_some() && shared == last;
        let kept = if joins { grown } else { file };
        all = all.saturating_add(kept.saturating_mul(2));
        paragraphs += usize::from(matches!(
            item.kind.as_deref(),
            Some("paragraph" | "section")
        ));
        last = shared;
    }
    all
}

/// The fonts that the settings of a command name.
fn font_names<'a>(item: &'a BatchItem<'_>) -> impl Iterator<Item = &'a str> {
    let props = item.props.iter().flat_map(Props::iter);
    let fonts = props.filter(|(key, _)| key.as_str().split('.').any(|part| part == "font"));
    fonts.flat_map(|(_, value)| {
        let names = match value {
            PropValue::List(names) => &names[..],
            _ => &[],
        };
        names.iter().map(String::as_str).chain(value.as_text())
    })
}

/// How many places a path addresses.
fn targets(item: &BatchItem<'_>) -> usize {
    1 + (item.path.as_deref()).map_or(0, |path| path.matches(',').count())
}

/// The bytes that the text of a command takes in the file at most.
fn text(item: &BatchItem<'_>) -> usize {
    let values = item.props.iter().flat_map(Props::iter);
    let values = values.map(|(_, value)| match value {
        PropValue::List(values) => values.iter().map(String::len).sum(),
        _ => value.as_text().map_or(0, str::len),
    });
    2 * values.sum::<usize>() + item.doc_fonts.as_deref().map_or(0, str::len)
}

#[cfg(test)]
mod tests;
