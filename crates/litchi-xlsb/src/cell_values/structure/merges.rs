//! The complete list of merged ranges of one worksheet.

use std::sync::Arc;

use super::{
    Edit, Error, Kind, Operation, Result, Selection, Selector, canonical_merge_ranges,
    resolve_catalog_position,
};
use crate::merged_cells::MergedCell;

impl Edit {
    /// The merged ranges of the selected worksheet, staged changes included.
    /// `Ok(None)` when the selector matches no tab.
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab and for a malformed stream.
    pub fn merged_ranges<'a>(
        &mut self,
        selector: impl Into<Selector<'a>>,
    ) -> Result<Option<Vec<MergedCell>>> {
        Ok(self
            .current_merges(&selector.into())?
            .map(|(_, ranges)| ranges))
    }

    /// Replace every merged range of the selected worksheet at once. An
    /// empty list removes them all. `Some(false)` reports that the worksheet
    /// has exactly these ranges already.
    ///
    /// ```
    /// use litchi_xlsb::merged_cells::MergedCell;
    /// let source = litchi_xlsb::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let ranges = vec![MergedCell::new(0, 1, 0, 2), MergedCell::new(4, 4, 0, 1)];
    /// assert_eq!(edit.set_merged_ranges(0, ranges.clone())?, Some(true));
    /// assert_eq!(edit.set_merged_ranges(0, ranges.clone())?, Some(false));
    /// assert_eq!(edit.merged_ranges(0)?, Some(ranges));
    /// # Ok::<(), litchi_xlsb::package::PackageError>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab, for an invalid, single-cell
    /// or overlapping range, for a new range that touches a table, and for more than
    /// [`crate::merged_cells::MAX_MERGED_CELL_RANGES`] ranges.
    pub fn set_merged_ranges<'a>(
        &mut self,
        selector: impl Into<Selector<'a>>,
        ranges: Vec<MergedCell>,
    ) -> Result<Option<bool>> {
        let Some((position, current)) = self.current_merges(&selector.into())? else {
            return Ok(None);
        };
        if current == ranges {
            return Ok(Some(false));
        }
        self.refuse_tables(position, &current, &ranges)?;
        self.stage_merges(position, ranges)?;
        Ok(Some(true))
    }

    /// Refuse a new range that touches a table: Excel cannot open the file.
    pub(super) fn refuse_tables(
        &self,
        position: usize,
        current: &[MergedCell],
        ranges: &[MergedCell],
    ) -> Result<()> {
        let workbook = self.base.workbook()?;
        let Some(sheet) = workbook.worksheet_for_catalog_position(position) else {
            return Ok(());
        };
        for table in workbook.tables_on_sheet(sheet) {
            let table = table.range;
            let table = MergedCell::new(
                table.first_row,
                table.last_row,
                table.first_column,
                table.last_column,
            );
            // Look for the few that meet a table before comparing the lists.
            if let Some(range) = ranges
                .iter()
                .find(|range| range.overlaps(&table) && !current.contains(range))
            {
                return Err(Error::MergeOverlapsTable {
                    range: range.clone(),
                    table,
                });
            }
        }
        Ok(())
    }

    /// The catalog position and the merged ranges of the selected worksheet.
    pub(super) fn current_merges(
        &mut self,
        selector: &Selector<'_>,
    ) -> Result<Option<(usize, Vec<MergedCell>)>> {
        self.ensure_prepared()?;
        let Some(position) = resolve_catalog_position(self.catalog()?, selector)? else {
            return Ok(None);
        };
        if self.catalog()?[position].kind != Kind::Worksheet {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "edit",
                "merged ranges belong to worksheets",
            ));
        }
        if let Some(index) = self.staged_merges(position) {
            let Operation::SetMergedRanges { ranges, .. } = &self.operations[index] else {
                return Err(Error::InvalidFormat(
                    "merge selection names another operation",
                ));
            };
            return Ok(Some((position, ranges.to_vec())));
        }
        let workbook = self.base.workbook()?;
        let worksheet = workbook
            .worksheet_for_catalog_position(position)
            .ok_or_else(|| {
                Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "edit",
                    "the selected tab has no worksheet part",
                )
            })?;
        Ok(Some((position, workbook.merged_cell_ranges(worksheet)?)))
    }

    /// Stage `ranges` as the complete list of one worksheet.
    pub(super) fn stage_merges(
        &mut self,
        catalog_position: usize,
        ranges: Vec<MergedCell>,
    ) -> Result<()> {
        let ranges: Arc<[MergedCell]> = canonical_merge_ranges(ranges)?.into();
        let operation = Operation::SetMergedRanges {
            catalog_position,
            ranges,
        };
        match self.staged_merges(catalog_position) {
            Some(index) => {
                self.operations[index] = operation;
                Ok(())
            },
            None => self.stage(operation),
        }
    }

    fn staged_merges(&self, position: usize) -> Option<usize> {
        self.operation_indexes
            .get(&Selection::Merges(position))
            .and_then(|indexes| indexes.first().copied())
    }
}
