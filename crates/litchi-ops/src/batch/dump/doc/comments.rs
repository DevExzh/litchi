//! Remember paragraph positions as the body is emitted. Add the references
//! last, in their stored order, so earlier marks count in later offsets.
use super::{Code, Error, FileFormat, Key, Out, Props, warn};
use crate::format::doc::Doc;
use litchi_core::Position;
use litchi_doc::CpRange;

#[derive(Default)]
pub(super) struct Anchors {
    paragraphs: Vec<(CpRange, usize)>,
    marks: Vec<u32>,
    restored: Vec<u32>,
    // An inline picture occupies one UTF-16 unit. A paragraph keeps its
    // offsets only if all its visible pictures reach the replay.
    pictures: std::collections::HashMap<usize, usize>,
    // End of each deletion and total omitted units through it.
    deletions: Vec<(u32, u32)>,
}

impl Anchors {
    pub(super) fn record(&mut self, doc: &Doc, content: &str, span: Option<CpRange>, index: usize) {
        let Some(span) = span else { return };
        let hidden = doc.parsed().deleted_ranges();
        let mut hidden = &hidden[hidden.partition_point(|r| r.end() <= span.start())..];
        let mut cp = span.start();
        for c in content.chars() {
            if let Some(r) = hidden.first()
                && r.contains(cp)
            {
                let end = r.end().min(span.end());
                if cp == span.start().max(r.start()) {
                    let prior = self.deletions.last().map_or(0, |&(_, n)| n);
                    self.deletions.push((end, prior + end - cp));
                }
                cp += c.len_utf16() as u32;
                if cp >= end {
                    hidden = &hidden[1..];
                }
                continue;
            }
            match c {
                '\u{5}' => self.marks.push(cp),
                '\u{1}' => *self.pictures.entry(index + 1).or_default() += 1,
                '\t' | '\u{2}' | '\u{b}' => {},
                _ if c.is_control() => return,
                _ => {},
            }
            cp += c.len_utf16() as u32;
        }
        if cp == span.end() {
            self.paragraphs.push((span, index + 1));
        }
    }

    fn deleted(&self, cp: u32) -> u32 {
        let i = self.deletions.partition_point(|&(end, _)| end <= cp);
        self.deletions[..i].last().map_or(0, |&(_, n)| n)
    }

    fn boundary(&self, cp: u32) -> Option<(usize, u32)> {
        let i = self.paragraphs.partition_point(|(span, _)| span.end() < cp);
        let (span, index) = *self.paragraphs.get(i)?;
        // A damaged or skipped comment leaves no mark in the replay.
        let count = |marks: &[u32]| {
            marks
                .partition_point(|&p| p < cp)
                .saturating_sub(marks.partition_point(|&p| p < span.start())) as u32
        };
        let offset = cp
            .checked_sub(span.start())?
            .checked_sub(count(&self.marks))?
            .checked_sub(self.deleted(cp) - self.deleted(span.start()))?;
        Some((index, offset + count(&self.restored)))
    }

    pub(super) fn emit(mut self, doc: &Doc, out: &mut Out, pictures: bool) {
        if !self.pictures.is_empty() {
            // Check the commands still present after the table budget
            // decision, using the paragraph recorded at emission.
            for item in &out.items {
                if item.kind.as_deref() == Some("picture")
                    && let Some(path) = item.parent.as_deref()
                    && let Some(index) = path
                        .strip_prefix("/body/p[")
                        .and_then(|p| p.strip_suffix(']'))
                        .and_then(|p| p.parse::<usize>().ok())
                    && let Some(n) = self.pictures.get_mut(&index)
                {
                    *n = n.saturating_sub(1);
                }
            }
            self.paragraphs
                .retain(|(_, i)| self.pictures.get(i).is_none_or(|n| *n == 0));
        }
        let reader = doc.parsed();
        let mut omitted = Vec::new();
        let mut emitted = Vec::new();
        let mut flattened = false;
        let mut moved = false;
        for i in 0..reader.comment_count() {
            let Ok(Some(c)) = reader.comment(Position::new(i)) else {
                omitted.push(i + 1);
                continue;
            };
            let at = c.reference_position;
            let to = c.range_end.unwrap_or(at);
            let deleted = reader.deleted_ranges();
            let inside = |cp| {
                deleted
                    .get(deleted.partition_point(|r| r.end() <= cp))
                    .is_some_and(|r| r.start() < cp)
            };
            if inside(to) || c.range_start.is_some_and(inside) {
                omitted.push(i + 1);
                continue;
            }
            let (Some((first, start)), Some((last, end))) = (
                self.boundary(c.range_start.unwrap_or(at)),
                self.boundary(to),
            ) else {
                omitted.push(i + 1);
                continue;
            };
            if self.marks.binary_search(&at).is_err()
                || c.author
                    .chars()
                    .chain(c.initials.chars())
                    .any(char::is_control)
                || c.text
                    .chars()
                    .any(|ch| ch.is_control() && !matches!(ch, '\r' | '\t'))
                || c.text.ends_with("\r\r")
            {
                omitted.push(i + 1);
                continue;
            }
            let text = c
                .text
                .strip_suffix('\r')
                .unwrap_or(&c.text)
                .replace('\r', "\n");
            let mut props = Props::new()
                .with(Key::wire("author"), c.author)
                .with(Key::wire("initials"), c.initials)
                .with(Key::wire("text"), text)
                .with(Key::wire("end"), i64::from(end));
            if let Some(metadata) = c.extended_metadata {
                flattened |= metadata.depth != 0 || metadata.is_ink;
                if let Some(date) = metadata.modified_at {
                    if litchi_doc::DateTime::from_minute(
                        date.year,
                        date.month,
                        date.day,
                        date.hour,
                        date.minute,
                    )
                    .is_none()
                    {
                        omitted.push(i + 1);
                        continue;
                    }
                    props.push(Key::wire("date"), crate::format::doc::comment_date(date));
                }
            }
            if c.range_start.is_some() {
                props.push(Key::wire("start"), i64::from(start));
                if first != last {
                    props.push(Key::wire("endParagraph"), last as i64);
                }
            } else {
                props.push(Key::wire("range"), false);
            }
            moved |= at != to;
            emitted.push(i + 1);
            let i = self.restored.partition_point(|&p| p <= to);
            self.restored.insert(i, to);
            super::marks::add(
                &mut out.items,
                &format!("/body/p[{first}]"),
                "comment",
                props,
            );
        }
        skipped(
            out,
            omitted.len(),
            &omitted,
            "because their text or anchors could not be restored",
        );
        let cut = if pictures {
            0
        } else {
            super::limits::fit_comments(&mut out.items, emitted.len())
        };
        skipped(
            out,
            cut,
            &emitted[emitted.len() - cut..],
            "to keep replay within its limits",
        );
        if moved {
            warn(
                out,
                "dump moved detached DOC comment references to the ends of their ranges",
            );
        }
        if flattened {
            warn(
                out,
                "dump writes DOC replies and ink annotations as ordinary text comments",
            );
        }
    }
}

/// Report at most three source paths, regardless of document size.
pub(super) fn skipped(out: &mut Out, count: usize, paths: &[usize], reason: &str) {
    use std::fmt::Write;
    if count == 0 {
        return;
    }
    let noun = if count == 1 { "comment" } else { "comments" };
    let mut message = format!("dump skipped {count} DOC {noun} {reason}.");
    for i in paths.iter().take(count.min(3)) {
        let _ = write!(message, " /comments/comment[{i}]");
    }
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
}

#[cfg(test)]
#[test]
fn a_full_batch_reports_the_source_positions_of_the_cut_comments() {
    let crate::File::Doc(doc) = crate::open_bytes(
        include_bytes!(
            "../../../../../../test-data/microsoft-office/word/word-review-controls.doc"
        )
        .to_vec(),
    )
    .unwrap() else {
        panic!("expected a DOC file")
    };
    let mut out = Out::new(FileFormat::Doc);
    let cap = crate::transaction::SemanticLimits::default().max_operations();
    out.items.resize_with(cap, || crate::BatchItem::new("meta"));
    let mut anchors = Anchors::default();
    let p = doc
        .parsed()
        .body_paragraph(Position::new(5))
        .unwrap()
        .unwrap();
    anchors.record(&doc, p.text().unwrap(), p.content_cp_range(), 5);
    anchors.emit(&doc, &mut out, false);
    assert_eq!(out.items.len(), cap);
    assert!(out.warnings.iter().any(|w|w.message().contains("skipped 2 DOC comments to keep replay within its limits. /comments/comment[1] /comments/comment[2]")));
}
