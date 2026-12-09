//! Text splices between retained picture, drawing and field characters.
use super::{DrawingDependency, Error, Refusal, Result, cp_overflow, drawing_dependency};
use std::ops::Range;

pub(super) fn anchor(ch: char) -> bool {
    matches!(ch, '\u{1}' | '\u{8}' | '\u{13}'..='\u{15}')
}

pub(super) fn crossing(text: &str) -> Error {
    Error::Refused(Refusal::DrawingDependency {
        dependency: drawing_dependency(text).unwrap_or(DrawingDependency::UnsupportedControl),
    })
}

/// Count matching Unicode scalars, returning byte lengths on both ends. A
/// splice never bisects the surrogate pair of a supplementary character.
fn common_edges(old: &str, new: &str) -> (usize, usize) {
    let prefix = old
        .chars()
        .zip(new.chars())
        .take_while(|(a, b)| a == b)
        .map(|(c, _)| c.len_utf8())
        .sum();
    let suffix = old[prefix..]
        .chars()
        .rev()
        .zip(new[prefix..].chars().rev())
        .take_while(|(a, b)| a == b)
        .map(|(c, _)| c.len_utf8())
        .sum();
    (prefix, suffix)
}

/// Interpret a plain paragraph assignment in displayed text. The changed
/// slice must belong to a single text segment outside field instructions.
/// An empty paragraph of objects has a single insertion point after them.
pub(super) fn with_displayed_text(raw: &str, new: &str) -> Result<String> {
    let mut spans = Vec::new();
    let mut visible = String::new();
    let mut fields = Vec::new();
    let mut empty_results = Vec::new();
    let mut instructions = 0usize;
    let mut start = 0;
    for (i, ch) in raw
        .char_indices()
        .filter(|(_, c)| anchor(*c))
        .chain(std::iter::once((raw.len(), '\0')))
    {
        if instructions == 0 && i > start {
            let offset = visible.len();
            visible.push_str(&raw[start..i]);
            spans.push((offset..visible.len(), start));
        }
        if ch == '\x15' && instructions == 0 && i == start && raw[..start].ends_with('\x14') {
            empty_results.push(i);
        }
        match ch {
            '\u{13}' => {
                fields.push(false);
                instructions += 1;
            },
            '\u{14}' => match fields.last_mut() {
                Some(result @ false) => {
                    *result = true;
                    instructions -= 1;
                },
                _ => return Err(crossing(raw)),
            },
            '\u{15}' => match fields.pop() {
                Some(false) => instructions -= 1,
                Some(true) => {},
                None => return Err(crossing(raw)),
            },
            _ => {},
        }
        start = i + ch.len_utf8();
    }
    if !fields.is_empty() {
        return Err(crossing(raw));
    }
    if visible == new {
        return Ok(raw.to_owned());
    }
    if visible.is_empty() {
        return match empty_results.as_slice() {
            [] => Ok(format!("{raw}{new}")),
            [at] => {
                let mut result = raw.to_owned();
                result.insert_str(*at, new);
                Ok(result)
            },
            _ => Err(crossing(raw)),
        };
    }
    let (left, right) = common_edges(&visible, new);
    let end = visible.len() - right;
    let mut slots = spans
        .iter()
        .filter(|(span, _)| span.start <= left && end <= span.end);
    let Some((slot, raw_start)) = slots.next() else {
        return Err(crossing(raw));
    };
    if slots.next().is_some() {
        return Err(crossing(raw));
    }
    let mut out = raw.to_owned();
    out.replace_range(
        raw_start + (left - slot.start)..raw_start + (end - slot.start),
        &new[left..new.len() - right],
    );
    Ok(out)
}

pub(super) struct Splice<'a> {
    pub(super) cps: Range<u32>,
    pub(super) text: &'a str,
}

pub(super) fn splices<'a>(cp: u32, old: &str, new: &'a str) -> Result<Vec<Splice<'a>>> {
    if !old
        .chars()
        .filter(|ch| anchor(*ch))
        .eq(new.chars().filter(|ch| anchor(*ch)))
    {
        return Err(crossing(old));
    }
    let mut changes = Vec::new();
    let mut cp = cp;
    for (before, after) in old.split(anchor).zip(new.split(anchor)) {
        let units =
            |s: &str| u32::try_from(s.encode_utf16().count()).map_err(|_overflow| cp_overflow());
        if before != after {
            let (left, right) = common_edges(before, after);
            if let Some(dependency) = drawing_dependency(&before[left..before.len() - right]) {
                return Err(Error::Refused(Refusal::DrawingDependency { dependency }));
            }
            let start = cp
                .checked_add(units(&before[..left])?)
                .ok_or_else(cp_overflow)?;
            let end = cp
                .checked_add(units(&before[..before.len() - right])?)
                .ok_or_else(cp_overflow)?;
            changes.push(Splice {
                cps: start..end,
                text: &after[left..after.len() - right],
            });
        }
        cp = cp
            .checked_add(units(before)?)
            .and_then(|n| n.checked_add(1))
            .ok_or_else(cp_overflow)?;
    }
    Ok(changes)
}
