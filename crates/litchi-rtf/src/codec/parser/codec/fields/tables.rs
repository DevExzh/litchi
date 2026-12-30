//! Field results have a separate text cache. Remember where its cells
//! ended without changing the offsets of its links or embedded objects.
use super::{ControlWord, Token};

pub(super) fn boundary(
    grid: &mut Vec<(usize, char)>,
    token: &Token<'_>,
    at: usize,
) -> crate::Result<()> {
    let separator = match token {
        Token::Control(ControlWord::TableCell) => '\t',
        Token::Control(ControlWord::TableRow) => {
            if grid.last() == Some(&(at, '\t')) {
                grid.pop();
            }
            '\n'
        },
        _ => return Ok(()),
    };
    crate::error::try_reserve_one(grid, "field table boundaries")?;
    grid.push((at, separator));
    Ok(())
}

impl crate::Package {
    /// Body fields containing tables, with the zero-based field index,
    /// UTF-8 body offset and displayed text in row order.
    pub fn body_table_results(&self) -> impl Iterator<Item = (usize, usize, String)> + '_ {
        self.model()
            .text_provenance()
            .field_tables
            .iter()
            .filter_map(|(index, grid)| {
                let f = self.fields().get(*index)?;
                let label = self.hyperlink_replay_text(*index)?;
                if label != f.result {
                    // The displayed label omits hidden runs. Its offsets no
                    // longer correspond to the raw cache.
                    return Some((*index, f.position, label.into_owned()));
                }
                let mut text = String::with_capacity(label.len() + grid.len());
                let mut start = 0;
                for &(end, c) in grid {
                    text.push_str(label.get(start..end)?);
                    text.push(c);
                    start = end;
                }
                text.push_str(label.get(start..)?);
                Some((*index, f.position, text))
            })
    }
}
