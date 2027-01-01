//! Restore ascending record order after a single line permutation.

use super::{Records, Result, Shift, get, is_cell_kind, kind, refused};

#[derive(Default)]
struct Run {
    source: Option<usize>,
    end: Option<usize>,
    destination: Option<usize>,
}

impl Run {
    fn record(&mut self, offset: usize, index: u32, to: u32) {
        if self.source.is_some() {
            self.end.get_or_insert(offset);
        }
        if index == to {
            self.source = Some(offset);
        }
        if index > to {
            self.destination.get_or_insert(offset);
        }
    }
    fn finish(&mut self, stop: usize, moves: &mut Vec<(usize, usize, usize)>) {
        if let Some(start) = self.source {
            moves.push((
                start,
                self.end.unwrap_or(stop),
                self.destination.unwrap_or(stop),
            ));
        }
        *self = Self::default();
    }
}

impl Shift<'_> {
    pub(super) fn reorder(&self, data: &mut [u8], to: u32) -> Result<()> {
        let mut moves = Vec::new();
        let mut run = Run::default();
        let mut prefix = None;
        let mut in_data = false;
        let mut columns = false;
        for r in Records::new(data, self.limits) {
            let r = r?;
            let at = r.offset();
            match r.kind() {
                kind::BEGIN_COL_INFOS if !self.rows => {
                    if columns {
                        return Err(refused("cannot move columns between layout blocks"));
                    }
                    columns = true;
                },
                kind::COL_INFO if !self.rows => run.record(at, get(r.payload(), 0)?, to),
                kind::END_COL_INFOS if !self.rows => run.finish(at, &mut moves),
                kind::BEGIN_SHEET_DATA => in_data = true,
                kind::END_SHEET_DATA => {
                    run.finish(at, &mut moves);
                    in_data = false;
                },
                kind::AC_BEGIN if in_data => prefix = Some(at),
                // The array or shared definition follows its owner. A
                // what-if table definition precedes the first result.
                kind::AC_END | kind::RW_DESCENT | kind::ARR_FMLA | kind::SHR_FMLA => {},
                kind::TABLE => {
                    if !self.rows {
                        prefix = Some(at);
                    }
                },
                kind::ROW_HDR => {
                    let start = prefix.take().unwrap_or(at);
                    if self.rows {
                        run.record(start, get(r.payload(), 0)?, to)
                    } else {
                        run.finish(start, &mut moves)
                    }
                },
                k if is_cell_kind(k) => {
                    // A block between cells does not start the next row.
                    let start = prefix.take().unwrap_or(at);
                    if !self.rows {
                        run.record(start, get(r.payload(), 0)?, to)
                    }
                },
                k if in_data && crate::cell_values::scalar_sst::is_unsupported_cell_family(k) => {
                    prefix = None;
                },
                _ if in_data => return Err(refused("cannot reorder rows with extra cell records")),
                _ => {},
            }
        }
        for (start, end, to) in moves {
            if end < start || end > data.len() || to > data.len() {
                return Err(refused("out-of-order worksheet records"));
            }
            let line = data[start..end].to_vec();
            if to < start {
                data.copy_within(to..start, to + line.len());
                data[to..to + line.len()].copy_from_slice(&line);
            } else if to > end {
                data.copy_within(end..to, start);
                data[to - line.len()..to].copy_from_slice(&line);
            }
        }
        Ok(())
    }
}
