//! Word stores inner row definitions in a separate nesttableprops group.
use super::{
    C, Commit, Edit, Error, Lexer, Rewrite, Selection, TableFormat, TableTarget, Token, body_words,
};
use crate::TableCellPath;

pub(in crate::edit) fn story<'a>(
    source: &'a super::Package,
    path: &TableCellPath,
) -> Option<&'a crate::model::provenance::StorySource> {
    let (table, coordinate) = inner_table(source, path)?;
    table
        .inner_rows
        .get(coordinate.row_index)?
        .cells
        .get(coordinate.cell_index)
}

fn inner_table<'a>(
    source: &'a super::Package,
    path: &TableCellPath,
) -> Option<(&'a super::Table<'a>, crate::TableCellCoordinate)> {
    let mut path = path.clone();
    let cell = path.nested.pop()?;
    let parent = crate::edit::table_cell(source, &path).ok()?;
    Some((&parent.nested_tables().get(cell.table_index)?.table, cell))
}

fn missing() -> Error {
    Error::unsupported_source(
        "this inner RTF row needs an explicit cell definition. Save the table in Word before changing its formatting",
    )
}

impl Edit {
    /// Format one inner cell, preserving the enclosing row definitions.
    ///
    /// # Errors
    /// Returns an error for an invalid path or an ambiguous row definition.
    pub fn commit_inner_cell(
        mut self,
        path: TableCellPath,
        patch: &TableFormat,
        text: Option<&str>,
    ) -> Result<Commit, Error> {
        let c = path.nested.last().ok_or_else(missing)?.cell_index;
        let target = TableTarget::Cell(usize::MAX, 0, c);
        if let Some(text) = text
            && crate::edit::table_cell(&self.source, &path)?.text() != text
        {
            if self.operation_count() != 0 {
                return Err(Error::PatchConflict);
            }
            let base = self.source.clone();
            let options = self.options();
            self.set_table_cell_text(path.clone(), text)?;
            let edited = self.commit()?.into_parts().0;
            let formatted =
                edited
                    .edit_with_options(options)
                    .format_cells(&[target], patch, Some(path))?;
            return Ok(Commit::new(base, formatted.into_parts().0, 1, Vec::new()));
        }
        self.format_cells(&[target], patch, Some(path))
    }
}

impl Rewrite<'_> {
    pub(super) fn inner(
        &mut self,
        input: &str,
        path: TableCellPath,
        rows: &mut Selection,
    ) -> Result<(), Error> {
        let source = &self.edit.source;
        let (table, cell) = inner_table(source, &path).ok_or_else(missing)?;
        let row = table.rows().get(cell.row_index).ok_or_else(missing)?;
        if cell.cell_index >= row.cell_count() {
            return Err(missing());
        }
        let range = &table
            .inner_rows
            .get(cell.row_index)
            .ok_or_else(missing)?
            .definition;
        let (start, mark) = (range.start, range.end);
        let arena = bumpalo::Bump::new();
        let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
            .for_document(source.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        if !matches!(tokens.get(mark), Some(Token::Control(C::NestedTableRow(_)))) {
            return Err(missing());
        }
        if !matches!(tokens.get(start), Some(Token::Control(C::TableRowDefaults))) {
            return Err(missing());
        }
        let words: Vec<_> = body_words(
            tokens.get(start..mark).ok_or_else(missing)?,
            spans.get(start..mark).ok_or_else(missing)?,
            input,
        )
        .collect();
        // Row ordinals repeat under different parents. The closing mark
        // identifies this row throughout verification on the source.
        rows.entry((usize::MAX, mark))
            .or_default()
            .push(cell.cell_index);
        self.definition(
            &words,
            &[cell.cell_index],
            row,
            cell.row_index,
            table.row_count(),
            input,
        )?;
        super::order_edits(&mut self.edits);
        Ok(())
    }
}
