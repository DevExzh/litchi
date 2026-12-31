//! Keep physical cell definitions and their stories in the same order.
//! Word can repeat the definition before the row mark, or put it only there.

use super::super::{Word, number};
use super::{
    C, Error, MAX_TABLE_CELLS_PER_ROW, Package, Row, Splices, TableChange, boundary, cell_text,
    unsafe_row,
};
use crate::TableCellMergeRole::{Continuation, First};
use crate::edit::StoryPlaces;

#[derive(Clone, Copy)]
pub(super) enum Cells<'a> {
    // The last member says whether every row changes.
    Insert(usize, &'a str, u16, bool),
    Delete(usize, Option<i32>, bool),
    Move(usize, usize),
}

impl TableChange<'_> {
    pub(super) fn cells(&self, t: usize, r: usize, width: Option<i32>) -> Option<Cells<'_>> {
        match *self {
            Self::InsertCell(i, j, at, text, width) if i == t && j.is_none_or(|n| n == r) => {
                Some(Cells::Insert(at, text, width, j.is_none()))
            },
            Self::DeleteCell(i, j, at) if i == t && j.is_none_or(|n| n == r) => {
                Some(Cells::Delete(at, width, j.is_none()))
            },
            Self::MoveColumn(i, from, to) if i == t => Some(Cells::Move(from, to)),
            _ => None,
        }
    }
}

#[cold]
fn merged() -> Error {
    Error::unsupported_source(
        "this change would split an RTF merge. Unmerge the cells in Word or choose a different column",
    )
}

impl TableChange<'_> {
    // Word can place the first boundary one twip into a merge. In
    // that case only the unmerged rows tell us which width to remove.
    pub(super) fn deleted_width(&self, t: usize, rows: &[Row<'_>]) -> Option<i32> {
        let Self::DeleteCell(table, _, at) = *self else {
            return None;
        };
        if t != table {
            return None;
        }
        let mut width = None;
        for row in rows {
            let cell = row.cells().get(at)?;
            if cell.merge().horizontal.is_some() {
                continue;
            }
            let left = if at == 0 {
                row.geometry().left_edge_twips().unwrap_or(0)
            } else {
                row.cells().get(at - 1)?.right_boundary()?
            };
            let w = cell.right_boundary()?.checked_sub(left)?;
            if w <= 0 || width.is_some_and(|old| old != w) {
                return None;
            }
            width = Some(w);
        }
        width
    }

    pub(super) fn check_cells(&self, row: &Row<'_>) -> Result<(), Error> {
        if let TableChange::InsertCell(_, Some(_), at, ..) | TableChange::DeleteCell(_, Some(_), at) =
            *self
            && row
                .cells()
                .iter()
                .skip(at)
                .any(|c| c.merge().vertical.is_some())
        {
            return Err(merged());
        }
        Ok(())
    }
}

impl Cells<'_> {
    // A removed merge anchor passes its story to the next grid slot.
    fn cut(self, row: &Row<'_>) -> Result<Option<usize>, Error> {
        let count = row.cell_count();
        let continuation = |i| {
            row.cells()
                .get(i)
                .is_some_and(|c: &crate::Cell<'_>| c.merge().horizontal == Some(Continuation))
        };
        match self {
            Self::Insert(at, text, w, _)
                if count < MAX_TABLE_CELLS_PER_ROW && at <= count && w != 0 =>
            {
                if continuation(at) && !text.is_empty() {
                    return Err(merged());
                }
                Ok(None)
            },
            Self::Delete(at, ..) if count > 1 && at < count => {
                if row
                    .cells()
                    .get(at)
                    .ok_or_else(unsafe_row)?
                    .merge()
                    .horizontal
                    == Some(First)
                    && continuation(at + 1)
                {
                    if !row
                        .cells()
                        .get(at + 1)
                        .ok_or_else(unsafe_row)?
                        .text()
                        .is_empty()
                    {
                        return Err(merged());
                    }
                    return Ok(Some(at + 1));
                }
                Ok(Some(at))
            },
            Self::Move(from, to) if from < count && to < count => {
                if row
                    .cells()
                    .get(from)
                    .ok_or_else(unsafe_row)?
                    .merge()
                    .horizontal
                    .is_some()
                    || continuation(to + usize::from(from < to))
                {
                    return Err(merged());
                }
                Ok(Some(from))
            },
            _ => Err(Error::unsupported_source(
                "choose a cell in every selected RTF row and keep at least one cell per row",
            )),
        }
    }

    fn order(self, count: usize, cut: Option<usize>) -> Vec<Option<usize>> {
        let mut order: Vec<_> = (0..count).map(Some).collect();
        if let Some(i) = cut {
            order.remove(i);
        }
        match self {
            Self::Insert(at, ..) => order.insert(at, None),
            Self::Move(from, to) => order.insert(to, Some(from)),
            Self::Delete(..) => {},
        }
        order
    }

    // Word lays out every row to the width in the first one. Shortening one
    // row must not narrow the others.
    pub(super) fn plan(
        self,
        input: &str,
        places: &StoryPlaces,
        key: (usize, usize),
        table: &crate::Table<'_>,
        words: &[Word<'_>],
        edits: &mut Splices,
    ) -> Result<(), Error> {
        let row = table.rows().get(key.1).ok_or_else(unsafe_row)?;
        let widest = match self {
            Self::Insert(.., false) | Self::Delete(.., false) => table
                .rows()
                .iter()
                .enumerate()
                .filter(|(r, _)| *r != key.1)
                .filter_map(|(_, row)| {
                    let right = row.cells().last()?.right_boundary()?;
                    right.checked_sub(row.geometry().left_edge_twips().unwrap_or(0))
                })
                .max(),
            _ => None,
        };
        let cut = self.cut(row)?;
        let order = self.order(row.cell_count(), cut);
        let mut found = false;
        for definition in words.chunk_by(|_, w| !matches!(w.control, C::TableRowDefaults)) {
            self.definition(input, definition, row, &order, widest, edits)?;
            found = true;
        }
        if !found {
            return Err(unsafe_row());
        }
        let (t, r) = key;
        let mut add = Vec::new();
        let before = match self {
            Self::Insert(at, text, ..) => {
                cell_text(&mut add, text)?;
                Some(at)
            },
            Self::Delete(..) => None,
            Self::Move(from, to) => Some(to + usize::from(from < to)),
        };
        let position = before
            .map(|i| places.cell_gap((t, r, i.min(row.cell_count() - 1)), i == row.cell_count()))
            .transpose()?;
        if let Some(index) = cut {
            let (range, keep) =
                places.take_cell((t, r, index), position.is_some().then_some(&mut add))?;
            edits.push((range, keep));
        }
        if let Some(at) = position {
            edits.push((at..at, add));
        }
        Ok(())
    }

    fn definition(
        self,
        input: &str,
        words: &[Word<'_>],
        row: &Row<'_>,
        order: &[Option<usize>],
        widest: Option<i32>,
        edits: &mut Splices,
    ) -> Result<(), Error> {
        let first = words
            .iter()
            .position(|w| w.name.starts_with("cl") || matches!(w.control, C::CellX(_)))
            .ok_or_else(unsafe_row)?;
        let (row_words, cell_words) = words.split_at_checked(first).ok_or_else(unsafe_row)?;
        let start = cell_words.first().ok_or_else(unsafe_row)?.span.start;
        let end = words.last().ok_or_else(unsafe_row)?.span.end;
        let left = number(words, "trleft").unwrap_or(0);
        let mut previous = left;
        let mut parts = Vec::new();
        let mut cursor = start;
        for part in cell_words.split_inclusive(|w| matches!(w.control, C::CellX(_))) {
            let (last, controls) = part.split_last().ok_or_else(unsafe_row)?;
            let C::CellX(edge) = *last.control else {
                return Err(unsafe_row());
            };
            let width = edge
                .checked_sub(previous)
                .filter(|n| *n > 0)
                .ok_or_else(unsafe_row)?;
            parts.push((cursor..last.span.start, controls, width, last, edge));
            previous = edge;
            cursor = last.span.end;
        }
        if parts.len() != row.cell_count() {
            return Err(unsafe_row());
        }
        let role = |i: usize| row.cells().get(i).and_then(|c| c.merge().horizontal);
        let mut resize = None;
        let mut marker = false;
        let at = match self {
            Self::Insert(i, ..) if role(i) == Some(Continuation) => Some(i),
            Self::Delete(i, ..) if role(i).is_some() => Some(i),
            _ => None,
        };
        if let Some(i) = at {
            let mut head = i;
            while role(head) == Some(Continuation) {
                head = head.checked_sub(1).ok_or_else(merged)?;
            }
            let mut tail = head;
            while role(tail + 1) == Some(Continuation) {
                tail += 1;
            }
            let first = parts.get(head).ok_or_else(merged)?;
            let span = parts.get(tail).ok_or_else(merged)?.4 - (first.4 - first.2);
            if head < tail
                && number(first.1, "clftsWidth") == Some(3)
                && number(first.1, "clwWidth") == Some(span)
            {
                let next = match self {
                    Self::Insert(_, _, width, _) => {
                        // Inside a Word merge, covered slots take one twip
                        // each and the last boundary carries the full span.
                        if first.2 == 1 {
                            marker = true;
                            let last = parts.get_mut(tail).ok_or_else(merged)?;
                            last.2 += i32::from(width) - 1;
                        }
                        span + i32::from(width)
                    },
                    Self::Delete(index, w, _) => {
                        let width = if first.2 == 1 {
                            w.ok_or_else(merged)?
                        } else {
                            parts.get(index).ok_or_else(merged)?.2
                        };
                        let cut = self.cut(row)?.ok_or_else(merged)?;
                        let last = if tail == cut { tail - 1 } else { tail };
                        let delta = parts.get(cut).ok_or_else(merged)?.2 - width;
                        let remaining = parts.get_mut(last).ok_or_else(merged)?;
                        remaining.2 = remaining
                            .2
                            .checked_add(delta)
                            .filter(|n| *n > 0)
                            .ok_or_else(merged)?;
                        span - width
                    },
                    _ => return Err(merged()),
                };
                resize = Some((head, next));
            }
        }
        let mut out = Vec::new();
        let mut edge = left;
        let bytes = input.as_bytes();
        let raw = |r| bytes.get(r).ok_or_else(unsafe_row);
        for (at, old) in order.iter().enumerate() {
            let Some(i) = *old else {
                let Self::Insert(_, _, width, _) = self else {
                    return Err(unsafe_row());
                };
                let index = at.min(parts.len() - 1);
                for word in parts.get(index).ok_or_else(unsafe_row)?.1 {
                    if !matches!(word.control, C::TableCellMerge(..) | C::Unknown(..))
                        && !matches!(word.name, "clftsWidth" | "clwWidth")
                    {
                        out.extend_from_slice(raw(word.span.clone())?);
                    }
                }
                if row
                    .cells()
                    .get(at)
                    .is_some_and(|c| c.merge().horizontal == Some(Continuation))
                {
                    out.extend_from_slice(br"\clmrg");
                }
                edge = edge
                    .checked_add(if marker { 1 } else { i32::from(width) })
                    .ok_or_else(unsafe_row)?;
                boundary(&mut out, edge, width)?;
                continue;
            };
            let (range, controls, width, last, original) = parts.get(i).ok_or_else(unsafe_row)?;
            let unmerge = role(i) == Some(First)
                && !order
                    .get(at + 1)
                    .is_some_and(|next| next.is_none_or(|j| role(j) == Some(Continuation)));
            let mut start = range.start;
            for w in *controls {
                let width = resize.filter(|(head, _)| *head == i && w.name == "clwWidth");
                if unmerge && w.name == "clmgf" || width.is_some() {
                    out.extend_from_slice(raw(start..w.span.start)?);
                    if let Some((_, n)) = width {
                        out.extend_from_slice(format!(r"\clwWidth{n}").as_bytes());
                    }
                    start = w.span.end;
                }
            }
            out.extend_from_slice(raw(start..range.end)?);
            edge = edge.checked_add(*width).ok_or_else(unsafe_row)?;
            if edge == *original {
                out.extend_from_slice(raw(last.span.clone())?);
            } else {
                out.extend_from_slice(format!(r"\cellx{edge}").as_bytes());
                if bytes.get(last.span.end - 1) == Some(&b' ') {
                    out.push(b' ');
                }
            }
        }
        if bytes.get(end - 1) == Some(&b' ') && !out.ends_with(b" ") {
            out.push(b' ');
        }
        let width = edge
            .checked_sub(left)
            .filter(|n| *n <= 31680 && edge <= 31680)
            .ok_or_else(unsafe_row)?;
        if number(words, "trftsWidth") == Some(3)
            && edge != previous
            && widest.is_none_or(|other| width > other)
        {
            for w in row_words {
                if w.name == "trwWidth" {
                    edits.push((w.span.clone(), format!(r"\trwWidth{width} ").into_bytes()));
                }
            }
        }
        edits.push((start..end, out));
        Ok(())
    }

    pub(super) fn verify(
        self,
        before: &Package,
        after: &Package,
        (t, r): (usize, usize),
        a: &Row<'_>,
        b: &Row<'_>,
    ) -> bool {
        let Ok(cut) = self.cut(a) else { return false };
        let order = self.order(a.cell_count(), cut);
        if order.len() != b.cell_count() || a.layout() != b.layout() || a.borders() != b.borders() {
            return false;
        }
        for (j, (old, y)) in order.iter().zip(b.cells()).enumerate() {
            let Some(i) = *old else {
                if !matches!(self,Self::Insert(_,s,w,_) if y.text()==s && y.preferred_width().and_then(|p|p.value())==Some(w))
                {
                    return false;
                }
                continue;
            };
            let Some(x) = a.cells().get(i) else {
                return false;
            };
            if x.text() != y.text()
                || x.layout() != y.layout()
                || x.shading() != y.shading()
                || x.borders() != y.borders()
                || (x.merge().horizontal != Some(First)
                    && x.preferred_width() != y.preferred_width())
                || x.padding() != y.padding()
                || x.spacing() != y.spacing()
                || x.merge().vertical != y.merge().vertical
                || x.paragraphs() != y.paragraphs()
                || !crate::edit::destination_splice::same_cell_format(
                    before,
                    after,
                    (t, r, i),
                    j,
                    x.paragraphs().len(),
                )
            {
                return false;
            }
        }
        true
    }
}
