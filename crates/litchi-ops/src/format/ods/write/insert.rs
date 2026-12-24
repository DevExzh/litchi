//! Resolve one worksheet and plan positions in the grid after each insert.
use super::{
    Commit, LogicalRowOperation, Ods, Path, PathArg, Position, Predicate, Result, Row,
    SemanticLimits, Step, finish, line_end, sheet_name, sheet_target,
};

impl Ods {
    pub(crate) fn insert_rows(
        &self,
        parent: &PathArg<'_>,
        positions: &[Option<usize>],
        limits: &SemanticLimits,
    ) -> Result<(Commit, Vec<Path<'static>>)> {
        self.admit_edit()?;
        let sheet = sheet_target(self, parent)?;
        let name = sheet_name(self, sheet as u32)?;
        let end = if positions[0].is_none() {
            line_end(self, sheet as u32, false)? as usize
        } else {
            0
        };
        let mut edits = Vec::with_capacity(positions.len());
        let mut paths = Vec::with_capacity(positions.len());
        for position in positions {
            let at = position.unwrap_or(end);
            edits.push(LogicalRowOperation::Insert {
                at,
                rows: vec![Row::new()],
            });
            paths.push(Path::from_steps([
                Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
                Step::new("row").with(Predicate::Index(Position::new(at))),
            ]));
        }
        let mut edit = self.leaf_edit()?;
        edit.edit_logical_rows(&name, &edits)
            .map_err(|error| self.structural_error(error, None))?;
        let commit = finish(self, edit, edits.len(), limits)?;
        self.check_source()?;
        Ok((commit, paths))
    }
}
