//! Reuse complete plain runs as bookmark labels. Keep the runs until the
//! corresponding command has passed uniqueness and replay limits.

use super::{InlineObject, Out};
use crate::{Key, format::rtf::Node};
use std::ops::Range;

#[derive(Default)]
pub(in crate::batch::dump) struct Labels {
    next: usize,
    pub(super) spans: Vec<(usize, Range<usize>, bool)>,
}

pub(in crate::batch::dump) fn record(out: &mut Out, node: &Node<'_>, first: usize) {
    let package = node.file().package();
    let marks = package.raw().bookmarks().bookmarks();
    let plan = &mut out.rtf_tables.labels;
    if plan.next >= marks.len() || !package.tables().is_empty() || out.limit_rtf_scripts {
        return;
    }
    let Some(p) = node.body_paragraph() else {
        return;
    };
    let range = p.text_range();
    let begin = plan.next;
    while marks
        .get(plan.next)
        .is_some_and(|m| m.position <= range.end)
    {
        plan.next += 1;
    }
    let chunk = marks.get(begin..plan.next).unwrap_or_default();
    if !chunk.iter().any(|m| !m.content.is_empty()) || !node.file().breaks().is_empty() {
        return;
    }
    // A replay starts with no styles or language defaults and primary
    // font zero. Keep the ordinary run commands if inheritance could differ.
    let raw = package.raw();
    let defaults = raw.default_formatting();
    let mut fonts = defaults.fonts;
    if fonts.primary.take().unwrap_or_default() != 0
        || fonts != Default::default()
        || defaults.character().is_some()
        || defaults.paragraph().is_some()
        || *raw.language_defaults() != Default::default()
        || !raw.theme_languages().is_empty()
        || raw.theme().is_some()
        || raw.document_direction().is_some()
        || !raw.stylesheet().styles().is_empty()
    {
        return;
    }
    let mut suffix = range.end;
    for mark in chunk.iter().rev() {
        if mark.position + mark.content.len() == suffix {
            suffix = mark.position;
        }
    }
    let mut at = range.start;
    let mut prefix = range.start;
    let mut runs = p.runs();
    let mut command = first;
    for (i, mark) in chunk.iter().enumerate() {
        let end = mark.position + mark.content.len();
        let leading = mark.position == prefix && mark.position < suffix;
        if mark.content.is_empty()
            || mark.position < at
            || end > range.end
            || (!leading && mark.position < suffix)
            || mark.content.chars().any(|c| c.is_control() && c != '\t')
        {
            continue;
        }
        let mut start = None;
        while at < end {
            let Some(run) = runs.next() else { return };
            let Some(item) = out.items.get(command) else {
                return;
            };
            if item.kind.as_deref() != Some("run")
                || item
                    .props
                    .as_ref()
                    .and_then(|props| props.get(Key::wire("text")))
                    .and_then(|v| v.as_text())
                    != Some(run.text())
            {
                return;
            }
            if at == mark.position {
                start = Some(command);
            }
            if at >= mark.position && !InlineObject::plain_bookmark_run(run) {
                start = None;
            }
            command += 1;
            at += run.text().len();
        }
        if at == end
            && let Some(start) = start
        {
            plan.spans.push((begin + i, start..command, leading));
            if leading {
                prefix = end;
            }
        }
    }
}

type Label = (usize, Range<usize>, bool, usize);

/// A skipped or rich label breaks a chain at the paragraph edge. Only
/// replace runs reachable from the edge after all the admission checks.
pub(super) fn settle(
    out: &mut Out,
    marks: &[litchi_rtf::Bookmark<'_>],
    range: Range<usize>,
    pending: &mut Vec<Label>,
    replaced: &mut Vec<usize>,
) -> bool {
    let mut suffix = range.end;
    for (i, _, leading, _) in pending.iter().rev() {
        if !leading
            && let Some(mark) = marks.get(*i)
            && mark.position + mark.content.len() == suffix
        {
            suffix = mark.position;
        }
    }
    let mut prefix = range.start;
    let mut exact = true;
    for (i, span, leading, command) in pending.drain(..) {
        if let Some(mark) = marks.get(i)
            && (if leading {
                mark.position == prefix
            } else {
                mark.position >= suffix
            })
        {
            if leading {
                prefix += mark.content.len();
            }
            replaced.extend(span);
        } else if let Some(item) = out.items.get_mut(command) {
            item.kind = None;
            exact = false;
        }
    }
    exact
}

// The shared replay counter is compiled with the DOCX adapter.
#[cfg(all(test, feature = "docx"))]
#[test]
fn one_bookmark_after_formatted_paragraphs_needs_no_trial_replay() {
    use crate::batch::dump::trial::REPLAYS;

    let body = r"\pard {\b Hello}\par ".repeat(700);
    let input = format!(
        r"{{\rtf1\ansi\pard {body}\pard Read {{\*\bkmkstart Mark}}Word{{\*\bkmkend Mark}}\par}}"
    );
    let file = crate::open_bytes(input.into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("bookmark"))
    );
}
