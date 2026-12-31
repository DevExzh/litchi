//! Fill the stored span of a worksheet row or column in the layout transaction.

use super::super::dimension_write::{DimensionKind, DimensionTarget};
use super::{
    Address, CellOperation, CellTarget, Code, Error, FileFormat, Props, Result, SemanticLimits,
    Xlsx, allocation, array, check_range_area, for_workbook, native_property_error, numeric,
    per_target_charge, staged_bytes_limit, xlsx,
};
use xlsx::{Cell, Content};

pub(in crate::format::xlsx) struct Fill<'a> {
    pub(in crate::format::xlsx) layout: Props<'a>,
    cells: Props<'a>,
    key: &'a str,
    file: &'a Xlsx,
}

impl<'a> Fill<'a> {
    pub(in crate::format::xlsx) fn split(file: &'a Xlsx, props: &'a Props<'_>) -> Option<Self> {
        let payload = |k: &crate::Key<'_>| {
            k.eq_ignore_ascii_case("value") || k.eq_ignore_ascii_case("formula")
        };
        let (key, _) = props.iter().find(|(k, _)| payload(k))?;
        let mut layout = Props::new();
        let mut cells = Props::new();
        for (k, v) in props.iter() {
            let target = if payload(k) { &mut cells } else { &mut layout };
            target.push(k.reborrow(), v.reborrow());
        }
        Some(Self {
            layout,
            cells,
            key: key.as_str(),
            file,
        })
    }

    pub(in crate::format::xlsx) fn error(&self, error: Error) -> Error {
        if matches!(
            error.code(),
            Code::UnsupportedCapability | Code::UnsupportedProperty | Code::DocumentProtected
        ) {
            error
                .caused_by_argument(Code::UnsupportedProperty)
                .with_property_wire(self.key)
        } else {
            error
        }
    }

    pub(in crate::format::xlsx) fn stage(
        &self,
        source: &xlsx::Package,
        edit: &mut xlsx::workbook::Edit,
        bands: &[DimensionTarget],
        format: Option<&Option<Box<str>>>,
        mut staged: usize,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let mut op = for_workbook(self.file, &self.cells, limits)?;
        op.number_format = format.cloned();
        let charge = per_target_charge(&op, limits)?;
        let cells = expand(source, bands, charge, limits)?;
        staged = staged.saturating_add(charge.saturating_mul(cells.len()));
        if staged > limits.max_staged_bytes() {
            return Err(staged_bytes_limit(staged, limits.max_staged_bytes()));
        }
        if let Some(number) = self.cells.cell_number() {
            op.inferred = numeric::prepare(self.file, &cells, &op, number)?;
        }
        let array = array::existing(source, &cells)?;
        let mut index = 0;
        for group in cells.chunk_by(|a, b| a.sheet == b.sheet) {
            let origin = group[0].address;
            let position = group[0].sheet;
            edit.reserve_cell_capture(position, origin, 0)?;
            let original = source.workbook_ref().sheet(position)?.ok_or_else(missing)?;
            let mut sheet = edit.sheet(position)?.ok_or_else(missing)?;
            if let Some(area) = array {
                sheet.edit_array(area, None, &[], false)?;
                if matches!(op.payload, Some(CellOperation::Clear)) {
                    return Ok(());
                }
            }
            for cell in group {
                let at = cell.address;
                let before = original.cell(at)?;
                // Removing an array also cleared equal cached follower values.
                let stored = before.stored().filter(|_| array.is_none());
                match &op.payload {
                    Some(CellOperation::Clear) => {
                        sheet.clear(at)?;
                    },
                    Some(CellOperation::Set(Content::Formula(formula))) => {
                        let translated = formula
                            .translated(origin, at)
                            .map_err(|e| native_property_error(e, self.key))?;
                        staged = staged.saturating_add(
                            translated.text().len().saturating_sub(formula.text().len()),
                        );
                        if staged > limits.max_staged_bytes() {
                            return Err(staged_bytes_limit(staged, limits.max_staged_bytes()));
                        }
                        // An unchanged expression keeps its cached value.
                        if !matches!(stored, Some(Cell::Formula(f)) if f.kind() == translated.kind() && f.text() == translated.text())
                        {
                            sheet.set(at, translated)?;
                        }
                    },
                    Some(CellOperation::Set(content)) => {
                        // Preserve equal rich strings, including the producer's run markup.
                        if op.inferred.is_some()
                            || !matches!((content, stored), (Content::Value(v), Some(Cell::Value(old))) if v == old)
                        {
                            numeric::set(&mut sheet, at, op.inferred.as_deref(), index, content)?;
                        }
                    },
                    _ => unreachable!("only value and formula are admitted for a band"),
                }
                // Column formatting updates existing records at commit. A new
                // cell would otherwise inherit the previous column default.
                if before.is_missing()
                    && let Some(code) = format
                    && !matches!(op.payload, Some(CellOperation::Clear))
                {
                    sheet.number_format(at, code.as_deref())?;
                }
                index += 1;
            }
        }
        Ok(())
    }
}

fn missing() -> Error {
    Error::new(Code::NotFound, "missing worksheet").with_format(FileFormat::Xlsx)
}

/// The dimension resolver already sorted and deduplicated the selection.
fn expand(
    source: &xlsx::Package,
    bands: &[DimensionTarget],
    charge: usize,
    limits: &SemanticLimits,
) -> Result<Vec<CellTarget>> {
    let mut cells = Vec::new();
    for group in bands.chunk_by(|a, b| a.sheet == b.sheet) {
        let sheet = group[0].sheet;
        let extent = source
            .workbook_ref()
            .sheet(sheet)?
            .ok_or_else(missing)?
            .stored_extent()?;
        let rows = group[0].kind == DimensionKind::Row;
        let span = extent.map_or(0..1, |area| {
            if rows {
                area.start().column().get()..area.end().1
            } else {
                area.start().row().get()..area.end().0
            }
        });
        let count = group.len().saturating_mul(span.len());
        check_range_area(cells.len().saturating_add(count), charge, limits)?;
        cells
            .try_reserve(count)
            .map_err(|e| allocation("XLSX fill cells", e))?;
        for band in group {
            for offset in span.clone() {
                let (r, c) = if rows {
                    (band.index, offset)
                } else {
                    (offset, band.index)
                };
                let address = Address::at(r, c)
                    .map_err(|_| Error::new(Code::OutOfRange, "fill exceeds worksheet bounds"))?;
                cells.push(CellTarget { sheet, address });
            }
        }
    }
    Ok(cells)
}
