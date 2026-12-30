//! Insert one piece for the entire table and split only its paragraph runs.
use super::{PapxRun, ParagraphCopy, Result, RevisionEditor, corrupted};
use crate::parts::fkp::ParagraphHeight;
use crate::tracked_revision::codec::papx_table_state;

impl RevisionEditor {
    pub(crate) fn insert_table_block(
        &mut self,
        at: u32,
        units: Vec<u16>,
        cell: &[u8],
        marks: &[(usize, Vec<u8>)],
    ) -> Result<()> {
        let length = u32::try_from(units.len()).map_err(|_| corrupted("DOC table too large"))?;
        let copy = ParagraphCopy {
            runs: vec![(length, Vec::new())],
            units,
            papx: vec![0, 0],
            phe: ParagraphHeight {
                info_field: 0,
                reserved: 0,
                dxa_col: 0,
                dym_line_or_height: 0,
            },
        };
        let mut next = self.clone();
        next.stage_block(at, &copy, if at == self.main_ccp { 13 } else { 7 })?;
        let whole = next
            .papx
            .pop()
            .ok_or_else(|| corrupted("missing DOC table run"))?;
        let mut start = whole.start;
        let cell_state = papx_table_state(cell)?;
        let mut rows = marks.iter();
        let mut current = rows
            .next()
            .ok_or_else(|| corrupted("missing DOC row layout"))?;
        let row_state = papx_table_state(&current.1)?;
        let mut column = 0;
        for (i, &unit) in copy.units.iter().enumerate() {
            if unit != 7 {
                continue;
            }
            let end = whole.start + 2 * (i as u32 + 1);
            let (props, state) = if column == current.0 {
                column = 0;
                let mark = current.1.as_slice();
                if let Some(next) = rows.next() {
                    current = next;
                }
                (mark, row_state)
            } else {
                column += 1;
                (cell, cell_state)
            };
            next.papx
                .push(PapxRun::new(start, end, props.to_vec(), state, copy.phe));
            start = end;
        }
        if start < whole.end {
            next.papx.push(PapxRun::new(
                start,
                whole.end,
                copy.papx,
                Default::default(),
                copy.phe,
            ));
        }
        next.finish_paragraph_insertions()?;
        *self = next;
        Ok(())
    }
}
