//! What a DOC dump leaves out near the limits of its replay.
//!
//! The extra paragraph settings go first and the sections next. The text
//! behind a break has a command of its own, and without the break it belongs
//! to the command that adds the paragraph. So a dump with fewer sections is
//! read from the document again, which keeps every text at its place.
//!
//! Bound the history before trying a replay. For tables, a lower bound
//! on required text also identifies a mode that already fails without them.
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
    // Comment commands have already passed the limit check with their
    // original source positions available for warnings.
    if matches!(
        dump.doc_pictures,
        super::pictures::Plan::Checked | super::pictures::Plan::Retry
    ) || dump.items.last().is_some_and(comment)
        || certainly_fits(&dump.items)
        || dump.doc_header_drawings
            && plain_headers(&dump.items, &history(&mut dump.items.iter()))
                <= SemanticLimits::default().max_snapshot_bytes()
        || super::pictures::plain_body(&dump.items)
    {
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
    let required = plain
        .items
        .iter()
        .filter(|i| !paragraphs::is_extra(i) && i.kind.as_deref() != Some("picture"));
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

/// Drop only a suffix of comments. Its length identifies the original
/// comments even when earlier anchors were omitted.
pub(super) fn fit_comments(items: &mut Vec<BatchItem<'static>>, count: usize) -> usize {
    if count == 0 || certainly_fits(items) {
        return 0;
    }
    // Comments are last and can depend on earlier reference marks.
    let at = items.len() - count;
    // Best effort retains the first and last edits of each group of
    // up to 256 plain appends. These short commands fit its MiB buffer.
    let limits = SemanticLimits::default();
    if within_limits(items, limits) && appends_end(&items[..at]) == at {
        let h = history(&mut items.iter());
        let groups = at.div_ceil(256);
        if h.atomic.saturating_add(h.file.saturating_mul(groups * 4)) <= limits.max_snapshot_bytes()
        {
            return 0;
        }
    }
    let mut ranks = vec![0; at];
    ranks.extend((1..).take(items.len() - at));
    let mut skipped = 0;
    trial::settle(
        FileFormat::Doc,
        items,
        &mut ranks,
        true,
        &|items, _| retained(items),
        &mut |_, _, _| skipped += 1,
    );
    skipped
}

fn comment(item: &BatchItem<'_>) -> bool {
    item.kind.as_deref() == Some("comment")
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
    // A picture must give way before the settings that would fit without
    // it. Rank both in the same trial. Tables already settled their pictures.
    let mut parts = [Vec::new(), Vec::new(), Vec::new(), Vec::new()];
    let tables = dump
        .items
        .iter()
        .any(|i| i.kind.as_deref() == Some("table"));
    let mut later = false;
    for (at, item) in dump.items.iter().enumerate().skip(1) {
        let parent = item.parent.as_deref().unwrap_or_default();
        let place = item.path.as_deref().unwrap_or(parent);
        let section = place.starts_with("/section[");
        if matches!(item.kind.as_deref(), Some("header" | "footer")) {
            later = section && place != "/section[1]";
        }
        let story = place.starts_with("/header[") || place.starts_with("/footer[");
        let part = if !tables && item.kind.as_deref() == Some("picture") {
            3
        } else if paragraphs::is_extra(item) {
            2
        } else {
            usize::from(is_break(item) || section || later && story)
        };
        parts[part].push(at);
    }
    let [text, sections, extras, pictures] = parts;
    let text = if both { text } else { Vec::new() };
    let needed = text.len() + sections.len();
    if needed == 0 && extras.is_empty() && !pictures.is_empty() && tables_fit(&dump.items) {
        return None;
    }
    let order = text
        .into_iter()
        .chain(sections)
        .chain(extras)
        .chain(pictures);
    for (rank, at) in (1..).zip(order) {
        ranks[at] = rank;
    }
    let (mut lost, mut skipped, mut picture) = (false, false, false);
    trial::settle(
        FileFormat::Doc,
        &mut dump.items,
        &mut ranks,
        true,
        &|items, _| retained(items),
        &mut |_, rank, item| {
            lost |= rank as usize <= needed;
            if item.kind.as_deref() == Some("picture") {
                picture = true;
            } else {
                skipped = true;
            }
        },
    );
    if picture && (skipped || lost) {
        dump.doc_pictures = super::pictures::Plan::Retry;
        return None;
    }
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

/// The byte and operation limits apart from the history.
pub(super) fn within_limits(items: &[BatchItem<'static>], limits: SemanticLimits) -> bool {
    let assigned = |item: &BatchItem<'_>| targets(item) * item.props.as_ref().map_or(1, Props::len);
    items.iter().map(assigned).sum::<usize>() <= limits.max_operations()
        && items.iter().map(text).sum::<usize>() <= limits.max_staged_bytes()
}

pub(super) fn certainly_fits(items: &[BatchItem<'static>]) -> bool {
    let limits = SemanticLimits::default();
    within_limits(items, limits) && retained(&mut items.iter()) <= limits.max_snapshot_bytes()
}

/// As in trial::settle, best effort matters only when the required text
/// alone can replay in that mode. The tables come after all that text.
pub(super) fn tables_fit(items: &[BatchItem<'static>]) -> bool {
    let limits = SemanticLimits::default();
    if !within_limits(items, limits) {
        return false;
    }
    let h = history(&mut items.iter());
    let cap = limits.max_snapshot_bytes();
    h.total <= cap || (h.required_min > cap && h.atomic <= cap)
}

/// Allow a full edit for marks and stories that rewrite several tables.
pub(super) const BODY_EDIT_BYTES: usize = 6_000;

#[derive(Default)]
struct History {
    total: usize,
    atomic: usize,
    required_min: usize,
    file: usize,
}

/// Both endpoints of every edit. Atomic replay can share more of them.
pub(in crate::batch::dump) fn retained(
    items: &mut dyn Iterator<Item = &BatchItem<'static>>,
) -> usize {
    history(items).total
}

/// Formatting pages are 512 bytes. Include the bin table entry and CFB
/// allocation overhead. A plain PAPX takes 17 bytes of index and four of
/// data (24 per page), a CHPX without properties takes five.
fn pages(bytes: usize) -> usize {
    bytes.div_ceil(512) * 530
}

fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> History {
    let mut h = History::default();
    // A blank file takes 15 KiB. Leave space for directory and stream rounding.
    let mut file = 24 * 1024_usize;
    let mut annotations = 0;
    let (mut pieces, mut chpx, mut rows) = (1, 12, 0);
    let (mut last, mut appending, mut added) = (None, false, false);
    let mut direct = 0_usize;
    let (mut names, mut fonts) = (BTreeSet::new(), 76_usize);
    for item in items {
        fonts = fonts.saturating_add(item.doc_fonts.as_deref().map_or(0, str::len));
        let shared = if item.doc_style_change().is_some() {
            Some("styles")
        } else {
            item.doc_list_change().map(|_| "lists")
        };
        let props = item.props.as_ref();
        let get = |key| props.and_then(|p| p.get(crate::Key::wire(key)));
        let path = item.path.as_deref().unwrap_or_default();
        let kind = item.kind.as_deref();
        let paragraph = kind == Some("paragraph")
            && item.parent.as_deref() == Some("/body")
            && props.is_none_or(|p| p.iter().all(|(k, _)| k.as_str() == "text"));
        let run = path.starts_with("/body/p[") && path.ends_with("/r[1]");
        let joins = added
            && run
            && props.is_some_and(|p| {
                p.iter().all(|(k, _)| {
                    matches!(k.as_str(), "font" | "size" | "size.cs" | "bold" | "italic")
                })
            });
        if joins
            && let Some(PropValue::List(slots)) = get("font")
            && slots.iter().filter(|s| !s.is_empty()).count() >= 3
        {
            // Each fresh paragraph and its direct font assignment publish
            // separately in best effort. For each earlier pair they append
            // a piece (12), a PAPX index (17) and two copies of the CHPX
            // (5 plus at least three four-byte font modifiers). Count only
            // 60 bytes, retained by all four endpoints of each later pair.
            direct += 1;
        }
        let bytes = text(item);
        let mut grown = bytes + bytes.div_ceil(64);
        grown += match shared {
            Some("styles") => 256,
            Some(_) if kind == Some("abstractNum") => 512,
            Some(_) => 128,
            None if paragraph || kind == Some("table") => {
                pieces += 1;
                chpx += 6;
                if !paragraph {
                    // A table is one piece, with a PAPX for each cell and row.
                    let data = get("data").and_then(PropValue::as_text).unwrap_or_default();
                    let n = 1 + data.matches(';').count();
                    rows += 530 * n + 40 * (n + data.matches(',').count());
                }
                // Append text up to the next page, both sets of formatting
                // pages, the piece table and the remaining position tables.
                640 + pages(chpx) + pages(22 * pieces) + rows + 13 * pieces
            },
            None if comment(item) => {
                // Two references, one paragraph per line, two split pieces,
                // character and paragraph pages, and all annotation tables.
                let lines = 1 + get("text")
                    .and_then(PropValue::as_text)
                    .map_or(0, |s| s.matches('\n').count());
                annotations += 240;
                pieces += 5;
                chpx += 64;
                rows += 40 * lines;
                BODY_EDIT_BYTES + 48 * pieces + rows + pages(chpx) + annotations
            },
            None if run => {
                // Split off the paragraph mark. A run edit only rewrites CHPX.
                chpx += 8;
                for (key, _) in props.into_iter().flat_map(Props::iter) {
                    chpx += match key.as_str() {
                        "font" => 20,
                        "size" | "size.cs" | "bold" | "italic" => 4,
                        _ => 16,
                    };
                }
                96 + pages(chpx)
            },
            None => {
                pieces += usize::from(kind == Some("section"));
                let n = if path == "/body > p" {
                    pieces
                } else {
                    targets(item)
                };
                BODY_EDIT_BYTES + 40 * pieces + rows + 2500 * n
            },
        };
        for name in font_names(item) {
            if names.insert(name) {
                fonts = fonts.saturating_add(42 + 2 * name.len());
                grown = grown.saturating_add(fonts);
            }
        }
        file = file.saturating_add(grown);
        let kept = if shared.is_some() && shared == last {
            grown
        } else {
            file
        };
        h.total = h.total.saturating_add(kept.saturating_mul(2));
        let grouped = if appending && (paragraph || joins) {
            grown
        } else {
            kept
        };
        h.atomic = h.atomic.saturating_add(grouped.saturating_mul(2));
        appending = paragraph || joins;
        added = paragraph
            && get("text")
                .and_then(PropValue::as_text)
                .is_some_and(|s| !s.is_empty());
        last = shared;
    }
    h.file = file;
    // Sum the 4 * 60 bytes over triples of pairs in document order.
    h.required_min = 40_usize
        .saturating_mul(direct)
        .saturating_mul(direct.saturating_sub(1))
        .saturating_mul(direct.saturating_sub(2));
    h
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
pub(super) fn text(item: &BatchItem<'_>) -> usize {
    let values = item.props.iter().flat_map(Props::iter);
    let values = values.map(|(_, value)| match value {
        PropValue::List(values) => values.iter().map(String::len).sum(),
        _ => value.as_text().map_or(0, str::len),
    });
    2 * values.sum::<usize>() + item.doc_fonts.as_deref().map_or(0, str::len)
}

// The initial set on the blank document's first paragraph is charged
// separately by both modes.
fn appends_end(items: &[BatchItem<'static>]) -> usize {
    let first = if items.get(1).and_then(|i| i.path.as_deref()) == Some("/body/p[1]") {
        2
    } else {
        1
    };
    let body = items
        .iter()
        .skip(first)
        .take_while(|i| {
            i.parent.as_deref() == Some("/body")
                && i.kind.as_deref() == Some("paragraph")
                && i.props
                    .as_ref()
                    .is_none_or(|p| p.iter().all(|(k, _)| k.as_str() == "text"))
                && text(i) <= 2048
        })
        .count();
    first + body
}

/// As for comments, best effort groups short plain appends. A watermark
/// also creates header slots and resets the page switches after the body.
/// The atomic bound already charges those separate edits in full.
fn plain_headers(items: &[BatchItem<'static>], h: &History) -> usize {
    let end = appends_end(items);
    if end > items.len()
        || !within_limits(items, SemanticLimits::default())
        || !items[end..].iter().all(|i| {
            i.kind.as_deref() == Some("header")
                || matches!(i.path.as_deref(), Some("/" | "/section[1]"))
        })
    {
        return usize::MAX;
    }
    // Appends publish formatting pages once per group. As in plain_body,
    // bound the template and the unformatted text and piece records before
    // any header edits. The final file also includes all the header tables.
    let body = items[..end]
        .iter()
        .fold(65536usize, |n, item| n.saturating_add(1024 + text(item)));
    h.atomic
        .saturating_add(body.saturating_mul(end.div_ceil(256) * 4))
}

/// The watermark comes after all existing commands have settled. Charge
/// every possible header copy and the two full endpoints of the final edit.
pub(in crate::batch::dump) fn watermark(dump: &mut Dump, source: &crate::format::doc::Doc) {
    let replay = crate::format::doc::replay_watermark(source);
    if matches!(replay, Ok(None)) {
        return;
    }
    // Leave the generic drawing notice in its original position whenever
    // a different drawing is still missing from the dump.
    if dump.doc_header_drawings
        && replay
            .as_ref()
            .ok()
            .and_then(Option::as_ref)
            .is_none_or(|(_, count)| source.parsed().header_shape_positions().len() == *count)
    {
        dump.warnings
            .retain(|w| w.message() != super::marks::DRAWINGS);
    }
    let warning = match replay {
        Ok(Some((props, _))) => {
            let history = history(&mut dump.items.iter());
            let retained = history.total.min(plain_headers(&dump.items, &history));
            let copies = 3 * (1 + breaks(&dump.items));
            super::marks::add(&mut dump.items, "/", "watermark", props);
            let limits = SemanticLimits::default();
            let bytes = text(dump.items.last().expect("just added the watermark"));
            let added = copies
                .saturating_mul(bytes + 4096)
                .saturating_add(32 * 1024);
            // Rewriting the story can append another copy of the original
            // paragraph, character and position tables.
            let total = retained
                .saturating_add(history.file.saturating_mul(4))
                .saturating_add(added.saturating_mul(2));
            if within_limits(&dump.items, limits)
                && total <= limits.max_snapshot_bytes()
                && added <= limits.max_staged_bytes()
            {
                return;
            }
            dump.items.pop();
            "dump skipped the DOC watermark to keep the replay within its limits"
        },
        _ => {
            "dump skipped DOC header drawings with a watermark that cannot be recreated as one text watermark"
        },
    };
    dump.warnings.push(
        Error::new(Code::UnsupportedProperty, warning)
            .with_format(FileFormat::Doc)
            .with_property_wire("watermark"),
    );
}

#[cfg(test)]
mod tests;
