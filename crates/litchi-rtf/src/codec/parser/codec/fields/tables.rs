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

impl super::Parser<'_> {
    pub(super) fn field_starts_row(&mut self) -> crate::Result<bool> {
        if !matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::TableRowDefaults))
        ) || self.current_table.is_some()
            || self.body_after_last_paragraph_break != self.body_text_len
        {
            return Ok(false);
        }
        self.current_state_mut()?.destination = super::Destination::DocumentBody;
        self.start_table_if_needed()?;
        if let Some(table) = self.text_provenance.table_starts.last_mut() {
            table.leading_field = Some(self.fields.len());
        }
        Ok(true)
    }
}

impl crate::Package {
    /// Display text of a field before the first row of this zero-based table.
    #[must_use]
    pub fn leading_cell_field_text(&self, table: usize) -> Option<std::borrow::Cow<'_, str>> {
        let index = self
            .model()
            .text_provenance()
            .table_starts
            .get(table)?
            .leading_field?;
        self.hyperlink_replay_text(index)
    }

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
