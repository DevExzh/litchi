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
    /// The region also spans unchanged text, because the changes were too
    /// many to splice separately.
    pub(super) retains_text: bool,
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
            // Splice from the end of the segment so earlier byte offsets keep
            // their CPs; the caller applies the list in reverse.
            let mut segment = Vec::new();
            let (regions, retains_text) = changed_regions(before, after);
            for (removed, added) in regions {
                if let Some(dependency) = drawing_dependency(&before[removed.clone()]) {
                    return Err(Error::Refused(Refusal::DrawingDependency { dependency }));
                }
                let start = cp
                    .checked_add(units(&before[..removed.start])?)
                    .ok_or_else(cp_overflow)?;
                let end = cp
                    .checked_add(units(&before[..removed.end])?)
                    .ok_or_else(cp_overflow)?;
                segment.push(Splice {
                    cps: start..end,
                    text: &after[added],
                    retains_text,
                });
            }
            changes.extend(segment);
        }
        cp = cp
            .checked_add(units(before)?)
            .and_then(|n| n.checked_add(1))
            .ok_or_else(cp_overflow)?;
    }
    Ok(changes)
}

/// The most edit regions a single segment is split into. A larger number of
/// scattered changes is spliced as one region from the first to the last.
const MAX_REGIONS: usize = 64;
/// The most word-level edits the difference search explores.
const MAX_EDITS: usize = 512;

/// Words, runs of white space, and single other characters: the units whose
/// unchanged occurrences keep their original runs and formatting.
fn tokens(text: &str) -> Vec<Range<usize>> {
    let class = |ch: char| {
        if ch.is_alphanumeric() {
            0u8
        } else if ch.is_whitespace() {
            1
        } else {
            2
        }
    };
    let mut out: Vec<Range<usize>> = Vec::new();
    let mut previous = None;
    for (i, ch) in text.char_indices() {
        let kind = class(ch);
        match out.last_mut() {
            Some(last) if previous == Some(kind) && kind != 2 => last.end = i + ch.len_utf8(),
            _ => out.push(i..i + ch.len_utf8()),
        }
        previous = Some(kind);
    }
    out
}

/// The changed (old, new) byte ranges of a segment, in order, from a
/// word-level shortest edit script (Myers 1986). Unchanged words between two
/// changes stay in their original runs, so each change takes the formatting
/// at its own position. Each region is narrowed to the characters that
/// actually differ.
///
/// Text needing more than [`MAX_EDITS`] word edits, or more than
/// [`MAX_REGIONS`] separate changes, becomes one region between the common
/// prefix and suffix. That region may hold unchanged words, which it would
/// give the formatting of its first character, so the flag is `true`.
fn changed_regions(old: &str, new: &str) -> (Vec<(Range<usize>, Range<usize>)>, bool) {
    let (prefix, suffix) = common_edges(old, new);
    let whole = (prefix..old.len() - suffix, prefix..new.len() - suffix);
    let (a_text, b_text) = (&old[whole.0.clone()], &new[whole.1.clone()]);
    let (a, b) = (tokens(a_text), tokens(b_text));
    let Some(script) = shortest_edit(&a, &b, |i, j| a_text[a[i].clone()] == b_text[b[j].clone()])
    else {
        return (vec![whole], true);
    };
    let mut regions = Vec::new();
    for (tokens_a, tokens_b) in script {
        let byte = |tokens: &[Range<usize>], span: &Range<usize>, base: usize, len: usize| {
            let start = tokens.get(span.start).map_or(len, |t| t.start);
            let end = if span.is_empty() {
                start
            } else {
                tokens[span.end - 1].end
            };
            base + start..base + end
        };
        let removed = byte(&a, &tokens_a, prefix, a_text.len());
        let added = byte(&b, &tokens_b, prefix, b_text.len());
        let (left, right) = common_edges(&old[removed.clone()], &new[added.clone()]);
        if removed.len() == left + right && added.len() == left + right {
            continue;
        }
        regions.push((
            removed.start + left..removed.end - right,
            added.start + left..added.end - right,
        ));
    }
    if regions.len() > MAX_REGIONS {
        return (vec![whole], true);
    }
    (regions, false)
}

/// Token ranges of `a` and `b` replaced by each change, from a greedy
/// shortest edit script. `None` when it needs more than [`MAX_EDITS`] edits.
#[expect(
    clippy::cast_possible_wrap,
    clippy::cast_sign_loss,
    reason = "token counts are bounded by the paragraph's text length"
)]
fn shortest_edit(
    a: &[Range<usize>],
    b: &[Range<usize>],
    same: impl Fn(usize, usize) -> bool,
) -> Option<Vec<(Range<usize>, Range<usize>)>> {
    let (n, m) = (a.len() as isize, b.len() as isize);
    let max = (a.len() + b.len()).min(MAX_EDITS) as isize;
    let offset = max + 1;
    let at = |k: isize| (k + offset) as usize;
    let mut v = vec![0isize; (2 * max + 3) as usize];
    // The frontier before each edit count, for the walk back.
    let mut trace = Vec::new();
    let mut edits = None;
    'search: for d in 0..=max {
        trace.push(v.clone());
        for k in (-d..=d).step_by(2) {
            let mut x = if k == -d || (k != d && v[at(k - 1)] < v[at(k + 1)]) {
                v[at(k + 1)]
            } else {
                v[at(k - 1)] + 1
            };
            let mut y = x - k;
            while x < n && y < m && same(x as usize, y as usize) {
                x += 1;
                y += 1;
            }
            v[at(k)] = x;
            if x >= n && y >= m {
                edits = Some(d);
                break 'search;
            }
        }
    }
    let total = edits?;
    // (old index, new index, deletion) of each edit, last first.
    let mut moves = Vec::new();
    let (mut x, mut y) = (n, m);
    for d in (1..=total).rev() {
        let v = &trace[d as usize];
        let k = x - y;
        let down = k == -d || (k != d && v[at(k - 1)] < v[at(k + 1)]);
        let previous = if down { k + 1 } else { k - 1 };
        let px = v[at(previous)];
        let py = px - previous;
        moves.push((px as usize, py as usize, !down));
        x = px;
        y = py;
    }
    let mut regions: Vec<(Range<usize>, Range<usize>)> = Vec::new();
    for (x, y, deletion) in moves.into_iter().rev() {
        let (old_end, new_end) = if deletion { (x + 1, y) } else { (x, y + 1) };
        match regions.last_mut() {
            Some((old, new)) if old.end == x && new.end == y => {
                old.end = old_end;
                new.end = new_end;
            },
            _ => regions.push((x..old_end, y..new_end)),
        }
    }
    Some(regions)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn apply(old: &str, new: &str) -> (String, Vec<(String, String)>) {
        let (regions, _) = changed_regions(old, new);
        let mut out = old.to_owned();
        for (removed, added) in regions.iter().rev() {
            out.replace_range(removed.clone(), &new[added.clone()]);
        }
        let parts = regions
            .into_iter()
            .map(|(r, a)| (old[r].to_owned(), new[a].to_owned()))
            .collect();
        (out, parts)
    }

    #[test]
    fn separate_changes_keep_the_unchanged_words_between_them() {
        let old = "Formatting sample: bold italic underline strikethrough.";
        let new = "Formatting sample: boldX italic underline strikethroughY.";
        let (out, parts) = apply(old, new);
        assert_eq!(out, new);
        assert_eq!(
            parts,
            [
                (String::new(), "X".to_owned()),
                (String::new(), "Y".to_owned())
            ]
        );
    }

    #[test]
    fn regions_reproduce_the_new_text() {
        for (old, new) in [
            ("first middle last", "first mended last"),
            ("a b c d e", "e d c b a"),
            ("", "new"),
            ("old", ""),
            ("one two three", "zero one three four"),
            ("caf\u{e9} \u{1F600} x", "caf\u{e8} \u{1F600} y"),
        ] {
            assert_eq!(apply(old, new).0, new, "{old:?} -> {new:?}");
        }
    }

    #[test]
    fn many_scattered_changes_become_one_region() {
        let old: String = (0..200).map(|i| format!("w{i} ")).collect();
        let new: String = (0..200).map(|i| format!("v{i} ")).collect();
        let (regions, retains_text) = changed_regions(&old, &new);
        assert_eq!(regions.len(), 1);
        assert!(retains_text);
        assert_eq!(apply(&old, &new).0, new);
    }

    #[test]
    fn text_past_the_edit_bound_becomes_one_retaining_region() {
        let old: String = (0..400).map(|i| format!("w{i} ")).collect();
        let new: String = (0..400).map(|i| format!("v{i} ")).collect();
        assert!(tokens(&old).len() > MAX_EDITS);
        let (regions, retains_text) = changed_regions(&old, &new);
        assert_eq!(regions.len(), 1);
        assert!(retains_text);
        assert_eq!(apply(&old, &new).0, new);
    }
}
