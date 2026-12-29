//! Remember paragraph positions as the body is emitted. Add the references
//! last, in their stored order, so earlier marks count in later offsets.
use super::{Key, Out, Props, warn};
use crate::format::doc::Doc;
use litchi_core::Position;
use litchi_doc::CpRange;

#[derive(Default)]
pub(super) struct Anchors {
    paragraphs: Vec<(CpRange, usize)>,
    marks: Vec<u32>,
    restored: Vec<u32>,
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

    pub(super) fn emit(mut self, doc: &Doc, out: &mut Out) {
        let reader = doc.parsed();
        let mut skipped = false;
        let mut flattened = false;
        let mut moved = false;
        for i in 0..reader.comment_count() {
            let Ok(Some(c)) = reader.comment(Position::new(i)) else {
                skipped = true;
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
                skipped = true;
                continue;
            }
            let (Some((first, start)), Some((last, end))) = (
                self.boundary(c.range_start.unwrap_or(at)),
                self.boundary(to),
            ) else {
                skipped = true;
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
                skipped = true;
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
                        skipped = true;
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
            let i = self.restored.partition_point(|&p| p <= to);
            self.restored.insert(i, to);
            super::marks::add(
                &mut out.items,
                &format!("/body/p[{first}]"),
                "comment",
                props,
            );
        }
        if skipped {
            warn(
                out,
                "dump skipped DOC comments whose text or anchor could not be restored",
            );
        }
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
