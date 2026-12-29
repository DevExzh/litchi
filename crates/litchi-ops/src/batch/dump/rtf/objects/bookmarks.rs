//! Reuse complete plain runs as bookmark labels. Keep the runs until the
//! corresponding command has passed uniqueness and replay limits.

use super::Out;
use crate::{Key, format::rtf::Node};
use litchi_rtf::edit::InlineObject;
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
    (paragraph, range): (usize, Range<usize>),
    pending: &mut Vec<Label>,
    replaced: &mut Vec<usize>,
    (seen, budget): (&mut std::collections::HashSet<String>, &mut usize),
    links: &mut [(usize, usize)],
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
    let staged = pending.len();
    pending.retain(|(i, _, leading, _)| {
        let Some(mark) = marks.get(*i) else {
            return false;
        };
        if *leading && mark.position == prefix {
            prefix += mark.content.len();
            return true;
        }
        if !leading && mark.position >= suffix {
            return true;
        }
        *budget += charge(mark);
        seen.remove(mark.name.as_ref());
        false
    });
    let exact = pending.len() == staged;
    let Some(&(_, _, _, first)) = pending.first() else {
        return exact;
    };
    // All runs of the body precede the first object. Only the object
    // indices can shift when we insert the labels. Remember
    // each link's adjusted command before the leading commands reverse.
    let mut offset = 0;
    for (index, _) in links {
        while pending.get(offset).is_some_and(|label| label.3 <= *index) {
            offset += 1;
        }
        *index += offset;
    }
    let mut others = out.items.split_off(first).into_iter();
    let mut previous = first;
    for (i, span, leading, index) in pending.drain(..) {
        out.items.extend(others.by_ref().take(index - previous));
        previous = index;
        if let Some(mark) = marks.get(i) {
            let mut item = crate::BatchItem::new("add");
            item.parent = Some(format!("/body/p[{}]", paragraph + 1).into());
            item.kind = Some("bookmark".into());
            item.index = leading.then_some(0);
            item.props = Some(super::bookmark(mark).1);
            out.items.push(item);
            replaced.extend(span);
        }
    }
    out.items.extend(others);
    exact
}

/// Bound the escaped content and both marker names before allocating a command.
pub(super) fn charge(mark: &litchi_rtf::Bookmark<'_>) -> usize {
    let extra = mark
        .content
        .bytes()
        .map(|b| match b {
            b'{' | b'}' | b'\\' => 1,
            b'\t' => 4,
            b if b.is_ascii() => 0,
            _ => 4,
        })
        .sum::<usize>();
    256 + mark.name.len() * 11 + mark.content.len() + extra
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
