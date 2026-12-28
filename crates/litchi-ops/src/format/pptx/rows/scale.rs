//! Table extents scale all grid lines on the selected axis.

use super::{Code, LimitKind, Result, SemanticLimits, TableOptions, TreeItem, bound, error};

impl TableOptions {
    pub(super) fn scale(
        &self,
        table: &TreeItem,
        native: &mut litchi_pptx::opened::Edit,
        slide: usize,
        shape: usize,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let mut count = 0usize;
        let mut charge = |n: usize| {
            count = count.saturating_add(n);
            bound(
                LimitKind::ExpandedTargets,
                count,
                limits.max_expanded_targets(),
            )?;
            bound(
                LimitKind::StagedBytes,
                count.saturating_mul(size_of::<i64>()),
                limits.max_staged_bytes(),
            )
        };
        if let Some(width) = self.frame[2] {
            let mut columns = table.handle.table()?.grid_columns()?;
            charge(columns.len())?;
            scale(&mut columns, width, "width")?;
            native
                .set_table_column_widths(slide, shape, &columns)
                .map_err(|e| dimension_error(e, "width"))?;
        }
        if let Some(height) = self.frame[3] {
            let index = table.table_index()?;
            let n = index.row_count()?;
            charge(n)?;
            let mut rows = Vec::with_capacity(n);
            for i in 0..n {
                rows.push(index.row_height(i)?.unwrap_or(super::TABLE_ROW_HEIGHT));
            }
            scale(&mut rows, height, "height")?;
            native
                .set_table_grid_heights(slide, shape, &rows)
                .map_err(|e| dimension_error(e, "height"))?;
        }
        Ok(())
    }
}

fn dimension_error(source: litchi_pptx::Error, name: &str) -> crate::Error {
    let err = crate::Error::from(source);
    if matches!(
        err.code(),
        Code::UnsupportedType | Code::UnsupportedCapability
    ) {
        error(
            Code::UnsupportedProperty,
            "this table has no editable grid or local frame extent",
        )
        .with_property_wire(name)
    } else {
        err.with_property_wire(name)
    }
}

fn scale(values: &mut [i64], extent: i64, key: &str) -> Result<()> {
    if values.is_empty() || values.iter().any(|v| *v <= 0) {
        return Err(error(
            Code::UnsupportedProperty,
            "proportional resizing needs positive grid dimensions",
        )
        .with_property_wire(key));
    }
    let total: i128 = values.iter().copied().map(i128::from).sum();
    // Round boundaries so the last one lands exactly on the requested extent.
    let mut source = 0i128;
    let mut start = 0;
    for value in values {
        source += i128::from(*value);
        let end = ((source * i128::from(extent) + total / 2) / total) as i64;
        if end <= start {
            return Err(error(
                Code::InvalidValue,
                "the scaled grid would have a zero dimension",
            )
            .with_property_wire(key));
        }
        *value = end - start;
        start = end;
    }
    Ok(())
}

pub(in crate::format::pptx) fn grid_matches(
    table: &TreeItem,
    key: &str,
    extent: i64,
) -> Result<bool> {
    let mut total = 0i128;
    if key == "width" {
        for width in table.handle.table()?.grid_columns()? {
            total += i128::from(width);
        }
    } else {
        let index = table.table_index()?;
        let rows = index.row_count()?;
        let mut explicit = rows != 0;
        for i in 0..rows {
            let height = index.row_height(i)?;
            explicit &= height.is_some_and(|h| h > 0);
            total += i128::from(height.unwrap_or(super::TABLE_ROW_HEIGHT));
        }
        // A content placeholder can be taller than the stored row minima.
        // Reapplying its displayed height must not distribute that extra
        // space over rows that already have their own heights.
        if explicit && total < i128::from(extent) && table.handle.view().placeholder().is_some() {
            return Ok(true);
        }
    }
    Ok(total == i128::from(extent))
}
