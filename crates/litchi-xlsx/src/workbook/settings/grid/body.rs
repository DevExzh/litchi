//! Preserve cell payloads and row properties when shifting the sheet data.

use super::{Change, GridResult, INVALID, Shift};
use litchi_sheet::{Cell, formula::text};
use std::fmt::Write;
use std::ops::Range;

#[derive(Default)]
pub(super) struct Edits(pub Vec<(Range<usize>, String)>);

impl Edits {
    // Share allocation and growth across all grid and metadata edits.
    #[inline(never)]
    pub(super) fn push(&mut self, edit: (Range<usize>, String)) {
        self.0.push(edit);
    }
}

#[inline(never)]
pub(super) fn inserted(change: Change<'_>, p: &str) -> String {
    let mut out = String::new();
    match change {
        Change::Rows(at, lines) => {
            for (i, row) in lines.iter().enumerate() {
                let r = at as usize + i + 1;
                write!(out, r#"<{p}row r="{r}""#).unwrap();
                if let Some(h) = row.height {
                    write!(out, r#" ht="{}" customHeight="1""#, h.get()).unwrap();
                }
                if row.hidden {
                    out.push_str(r#" hidden="1""#);
                }
                out.push('>');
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
            }
            if hidden {
                out.push_str(r#" hidden="1""#);
            }
            out.push_str("/>");
        },
        _ => {},
    }
    out
}

// Vertical shifts cross row containers. Keep one insertion slot per stored row
// and collect just the moving cells. A missing destination needs a new row.
struct Slot {
    row: u32,
    start: usize,
    at: usize,
    empty: bool,
}

#[derive(Default)]
pub(super) struct Up {
    slots: Vec<Slot>,
    moves: Vec<(u32, String)>,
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
    ) {
        let row = dest.row().get();
        if self.moves.last().is_none_or(|(r, _)| *r != row) {
            self.moves.push((row, String::new()));
        }
        let out = &mut self.moves.last_mut().unwrap().1;
        out.push_str(&xml[span.start..address.start]);
        out.push_str(&dest.a1());
        out.push_str(&xml[address.end..span.end]);
    }

    pub(super) fn place(self, p: &str, edits: &mut Edits) -> GridResult<()> {
        let mut rows = self.slots.into_iter().peekable();
        for (row, cells) in self.moves {
            while rows.peek().is_some_and(|s| s.row < row) {
                rows.next();
            }
            let slot = rows.peek().ok_or(INVALID)?;
            if slot.row != row {
                edits.push((
                    slot.start..slot.start,
                    format!(r#"<{p}row r="{}">{cells}</{p}row>"#, row + 1),
                ));
            } else if slot.empty {
                edits.push((slot.at - 2..slot.at, format!(">{cells}</{p}row>")));
            } else {
                edits.push((slot.at..slot.at, cells));
            }
        }
        Ok(())
    }
}

impl Shift {
    pub(super) fn ranges(self, value: &str, selection: bool) -> GridResult<Option<String>> {
        let mut out = String::new();
        for range in value.split_ascii_whitespace() {
            let (mut r, mut c, mut bottom, mut right) = text::parse_range(range).ok_or(INVALID)?;
            let (a, b) = if self.rows {
                (&mut r, &mut bottom)
            } else {
                (&mut c, &mut right)
            };
            if let Some((lo, hi)) = self.interval(*a, *b) {
                if lo >= self.limit() {
                    return Err(INVALID);
                }
                *a = lo;
                *b = hi.min(self.limit() - 1);
            } else if selection {
                *a = self.at;
                *b = self.at;
            } else {
                return Err("deletion would remove an entire worksheet feature range");
            }
            if !out.is_empty() {
                out.push(' ');
            }
            out.push_str(&text::range_text(r, c, bottom, right));
        }
        Ok((out != value).then_some(out))
    }
}
