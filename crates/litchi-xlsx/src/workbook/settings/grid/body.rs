//! Preserve cell payloads and row properties when shifting the sheet data.

use super::{
    Change, GridResult, INVALID, Shift,
    rules::{Offsets, Origins},
};
use crate::column::Width;
use litchi_sheet::{Cell, formula::text};
use std::fmt::Write;
use std::ops::Range;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum RangeKind {
    Reference,
    Cells,
    Selection,
    Coverage,
}

#[derive(Default)]
pub(super) struct Edits(pub Vec<(Range<usize>, String)>);

impl Edits {
    #[inline(never)]
    pub(super) fn sort_from(&mut self, first: usize) {
        self.0[first..].sort_unstable_by_key(|(r, _)| r.start);
    }

    // Apply only the edits made while scanning this row or cell.
    #[inline(never)]
    pub(super) fn take_record(
        &mut self,
        xml: &str,
        span: Range<usize>,
        out: &mut String,
    ) -> GridResult<()> {
        let mut pos = span.start;
        let first = self.0.len()
            - self
                .0
                .iter()
                .rev()
                .take_while(|(r, _)| r.start >= pos)
                .count();
        self.sort_from(first);
        for (range, text) in self.0.drain(first..) {
            out.push_str(xml.get(pos..range.start).ok_or(INVALID)?);
            out.push_str(&text);
            pos = range.end;
        }
        out.push_str(xml.get(pos..span.end).ok_or(INVALID)?);
        Ok(())
    }

    #[inline(never)]
    pub(super) fn insert(&mut self, at: usize, lines: Change<'_>, prefix: &str, width: Width) {
        self.push((at..at, inserted(lines, prefix, width)));
    }

    #[inline(never)]
    pub(super) fn remove(&mut self, range: Range<usize>) {
        self.push((range, String::new()));
    }

    #[inline(never)]
    pub(super) fn replace(&mut self, xml: &str, range: Range<usize>, new: String) {
        if xml[range.clone()] != new {
            self.push((range, new));
        }
    }

    #[inline(never)]
    pub(super) fn number(&mut self, at: Range<usize>, n: u32) {
        self.push((at, (n + 1).to_string()));
    }

    #[inline(never)]
    pub(super) fn formula(
        &mut self,
        xml: &str,
        range: Range<usize>,
        steps: &[super::references::Step<'_>],
        sheet: &str,
        local: Option<bool>,
    ) -> GridResult<()> {
        let raw = xml.get(range.clone()).ok_or(INVALID)?;
        if raw.contains('<') {
            return Err("formula contains nested XML markup");
        }
        let input = quick_xml::escape::unescape(raw).map_err(|_| INVALID)?;
        if let Some(out) = Shift::formula(&input, sheet, local, steps)? {
            self.push((range, litchi_core::xml::escape_xml(&out)));
        }
        Ok(())
    }

    // Share allocation and growth across all grid and metadata edits.
    #[inline(never)]
    pub(super) fn push(&mut self, edit: (Range<usize>, String)) {
        self.0.push(edit);
    }
}

/// `default` is the width of a new column without its own.
#[inline(never)]
pub(super) fn inserted(change: Change<'_>, p: &str, default: Width) -> String {
    let mut out = String::new();
    match change {
        Change::Rows(at, lines) => {
            for (i, row) in lines.iter().enumerate() {
                let r = at as usize + i + 1;
                write!(out, r#"<{p}row r="{r}""#).unwrap();
                if let Some(h) = row.height {
                    write!(out, r#" ht="{}" customHeight="1""#, h.get()).unwrap();
                }
                out.push_str(if row.hidden { r#" hidden="1">"# } else { ">" });
                for c in 0..row.cells {
                    write!(out, r#"<{p}c r="{}{r}"/>"#, text::column_letters(c)).unwrap();
                }
                write!(out, "</{p}row>").unwrap();
            }
        },
        Change::Column(at, width, hidden) => {
            let col = at + 1;
            write!(out, r#"<{p}col min="{col}" max="{col}""#).unwrap();
            if let Some(w) = width {
                write!(out, r#" width="{}" customWidth="1""#, w.get()).unwrap();
            } else {
                write!(out, r#" width="{}""#, default.get()).unwrap();
            }
            out.push_str(if hidden { r#" hidden="1"/>"# } else { "/>" });
        },
        _ => {},
    }
    out
}

// A cell moving up always has a destination before its source. Keep the
// insertion offsets of visited rows, and advance through them in row order.
struct Slot {
    row: u32,
    start: usize,
    at: usize,
    empty: bool,
}

#[derive(Default)]
pub(super) struct Up {
    slots: Vec<Slot>,
    cursor: usize,
    edits: Edits,
    last: Option<u32>,
    close: bool,
    visited: Vec<Range<u32>>,
    destinations: Vec<u32>,
}

impl Up {
    pub(super) fn row(&mut self, row: u32, start: usize, end: usize, empty: bool) {
        self.slots.push(Slot {
            row,
            start,
            at: end,
            empty,
        });
    }

    // A cell moving through a gap leaves a row there even if a later
    // command deletes it. Merge its path with earlier paths in source order.
    pub(super) fn visit(&mut self, mut start: u32, end: u32) {
        if start >= end {
            return;
        }
        while let Some(prev) = self.visited.last()
            && prev.end >= start
        {
            start = start.min(prev.start);
            self.visited.pop();
        }
        self.visited.push(start..end);
    }

    pub(super) fn before_band(&mut self, end: usize) -> GridResult<()> {
        self.slots.last_mut().ok_or(INVALID)?.at = end;
        Ok(())
    }

    pub(super) fn take(
        &mut self,
        xml: &str,
        span: Range<usize>,
        address: Range<usize>,
        dest: Cell,
        p: &str,
        edits: &mut Edits,
    ) -> GridResult<()> {
        let row = dest.row().get();
        if self.last != Some(row) {
            while self
                .slots
                .get(self.cursor)
                .is_some_and(|slot| slot.row < row)
            {
                self.cursor += 1;
            }
            self.finish(p);
            let &Slot {
                row: r,
                start,
                at,
                empty,
            } = self.slots.get(self.cursor).ok_or(INVALID)?;
            let (where_, body) = if row != r {
                (start..start, format!(r#"<{p}row r="{}">"#, row + 1))
            } else if empty {
                (at - 2..at, ">".to_owned())
            } else {
                (at..at, String::new())
            };
            self.close = !body.is_empty();
            self.edits.push((where_, body));
            self.last = Some(row);
            if !self.visited.is_empty() {
                self.destinations.push(row);
            }
        }
        let out = &mut self.edits.0.last_mut().ok_or(INVALID)?.1;
        write!(out, "{}{}", &xml[span.start..address.start], dest).unwrap();
        // A moving cell is inserted before the old record is deleted.
        // Consume its formula edits here so they travel with the cell.
        edits.take_record(xml, address.end..span.end, out)
    }

    fn finish(&mut self, p: &str) {
        if self.close
            && let Some((_, body)) = self.edits.0.last_mut()
        {
            write!(body, "</{p}row>").unwrap();
        }
    }

    pub(super) fn place(mut self, p: &str, edits: &mut Edits) {
        self.finish(p);
        if !self.visited.is_empty()
            && self
                .slots
                .iter()
                .enumerate()
                .any(|(i, s)| s.row != i as u32 || s.empty)
        {
            let mut slot = 0;
            let mut filled = self.destinations.into_iter().zip(self.edits.0).peekable();
            self.edits = Edits::default();
            for row in self.visited.into_iter().flatten() {
                if filled.peek().is_some_and(|(r, _)| *r == row) {
                    self.edits.push(filled.next().unwrap().1);
                    continue;
                }
                while self.slots[slot].row < row {
                    slot += 1;
                }
                let s = &self.slots[slot];
                if s.row != row {
                    self.edits.push((
                        s.start..s.start,
                        format!(r#"<{p}row r="{}"></{p}row>"#, row + 1),
                    ));
                } else if s.empty {
                    self.edits.push((s.at - 2..s.at, format!("></{p}row>")));
                }
            }
        }
        if self.edits.0.is_empty() {
            return;
        }
        self.edits.0.append(&mut edits.0);
        *edits = self.edits;
    }
}

impl Shift<'_> {
    pub(super) fn ranges(
        self,
        value: &str,
        kind: RangeKind,
    ) -> GridResult<(String, Offsets<'static>)> {
        let mut before = Origins::default();
        let mut after = Origins::default();
        let mut out = String::new();
        for range in value.split_ascii_whitespace() {
            let (mut r, mut c, mut bottom, mut right) = text::parse_range(range).ok_or(INVALID)?;
            before.include(r, c);
            if !self.inside(r, c, bottom, right) {
                after.include(r, c);
                if !out.is_empty() {
                    out.push(' ');
                }
                out.push_str(range);
                continue;
            }
            let (old_r, old_c) = (r, c);
            let far = if self.rows { right } else { bottom };
            let (a, b) = if self.rows {
                (&mut r, &mut bottom)
            } else {
                (&mut c, &mut right)
            };
            if let Some(order) = self.order() {
                if kind == RangeKind::Coverage {
                    order.pieces(*a, *b, &mut |lo, hi| {
                        let (r, c, s, d) = if self.rows {
                            (lo, old_c, hi, far)
                        } else {
                            (old_r, lo, far, hi)
                        };
                        if !out.is_empty() {
                            out.push(' ');
                        }
                        after.include(r, c);
                        out.push_str(&text::range_text(r, c, s, d));
                    });
                    continue;
                }
                if kind != RangeKind::Selection && order.translation(*a, *b).is_none() {
                    return Err(
                        "the move would split a hyperlink, array or filter. Move that range first",
                    );
                }
            }
            // Excel gives inserted lines the rule and protection coverage
            // of the preceding line, including at the trailing edge.
            let moved = if let Some(order) = self.order()
                && kind == RangeKind::Selection
            {
                Some((order.boundary(*a), order.boundary(*b)))
            } else if self.insert && kind == RangeKind::Coverage && *b + 1 == self.at {
                Some((*a, *b + self.count))
            } else if (kind == RangeKind::Reference || self.insert && kind == RangeKind::Coverage)
                && *a < *b
            {
                self.reference(*a, *b)
            } else {
                self.interval(*a, *b)
            };
            if let Some((lo, hi)) = moved {
                if lo >= self.limit() {
                    return Err(INVALID);
                }
                // The axis map is monotone. Taking the minima of the
                // surviving original coordinates maps the new corner back
                // to the old grid even if no area contains that corner.
                if self.band.is_some() {
                    if self.rows {
                        after.include(lo, old_c);
                    } else {
                        after.include(old_r, lo);
                    }
                } else if self.insert {
                    after.include(old_r, old_c);
                } else if self.rows {
                    after.include(self.survivor(old_r), old_c);
                } else {
                    after.include(old_r, self.survivor(old_c));
                }
                *a = lo;
                *b = hi.min(self.limit() - 1);
            } else if kind == RangeKind::Selection {
                *a = self.boundary(*a);
                *b = *a;
            } else {
                continue;
            }
            if !out.is_empty() {
                out.push(' ');
            }
            out.push_str(&text::range_text(r, c, bottom, right));
        }
        if self.band.is_some() || self.order().is_some() && kind == RangeKind::Coverage {
            after.rebase(self);
        }
        Ok((out, before.offsets(after)))
    }
}
