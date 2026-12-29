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

impl Ods {
    pub(crate) fn insert_conditions(
        &self,
        parent: &PathArg<'_>,
        items: &[crate::BatchItem<'_>],
        limits: &SemanticLimits,
    ) -> Result<(Commit, Vec<Path<'static>>)> {
        use super::super::feature_write::{cf_element, feature_path, native, new_cf};
        self.admit_edit()?;
        let sheet = sheet_target(self, parent)? as u32;
        let name = sheet_name(self, sheet)?;
        let mut formats = Vec::with_capacity(items.len());
        let mut shared = None;
        let separate = || {
            super::refusal(
                super::Code::UnsupportedCapability,
                "apply conditional formats individually",
            )
        };
        for item in items {
            let implied = item.kind.as_deref().and_then(cf_element);
            let (format, style) = new_cf(
                &name,
                None,
                implied,
                item.props.as_ref().ok_or_else(separate)?,
            )?;
            if format.conditions().next().is_none() || shared.as_ref().is_some_and(|s| s != &style)
            {
                return Err(separate());
            }
            shared = Some(style);
            formats.push(format);
        }
        let mut edit = self.leaf_edit()?;
        let first = edit
            .add_sheet_formats(&name, &formats, &shared.ok_or_else(separate)?)
            .map_err(native)?;
        let commit = finish(self, edit, items.len(), limits)?;
        if commit.after.cache().calc_only.get().is_some() {
            return Err(separate());
        }
        self.check_source()?;
        let paths = (first..first + items.len())
            .map(|i| feature_path(sheet, "cf", Some(i)))
            .collect();
        Ok((commit, paths))
    }
}

impl super::Target {
    pub(super) fn feature_parent(self) -> Result<super::super::feature_write::Parent> {
        use super::Target;
        let (sheet, reference) = match self {
            Target::Sheet(sheet) => (sheet, None),
            Target::Cell { sheet, row, column } => (sheet, Some((row, column, row, column))),
            Target::Range { sheet, rect } => (sheet, Some(rect)),
            _ => {
                return Err(super::refusal(
                    super::Code::UnsupportedType,
                    "worksheet features are added under a worksheet, a cell or a range",
                ));
            },
        };
        Ok(super::super::feature_write::Parent { sheet, reference })
    }
}

impl Ods {
    pub(in crate::format::ods) fn picture_parent(
        &self,
        path: &PathArg<'_>,
    ) -> Result<super::super::feature_write::Parent> {
        let node = crate::path::resolve::get(&super::Nav::with_indexed_rows(self), path)?;
        super::Target::of(&node).feature_parent()
    }
}
