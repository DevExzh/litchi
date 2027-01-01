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
    pub(in crate::format::xlsx) autofit: bool,
    cells: Props<'a>,
    key: &'a str,
    file: &'a Xlsx,
}

impl<'a> Fill<'a> {
    pub(in crate::format::xlsx) fn split(file: &'a Xlsx, props: &'a Props<'_>) -> Option<Self> {
        let payload = |k: &crate::Key<'_>| {
            k.eq_ignore_ascii_case("value")
                || k.eq_ignore_ascii_case("formula")
                || k.eq_ignore_ascii_case("type")
        };
        // In warning mode a blocked typed fill must not be retried as
        // a conversion of the old values after dropping just the value.
        let (key, _) = props
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("type"))
            .or_else(|| props.iter().find(|(k, _)| payload(k)))?;
        let mut layout = Props::new();
        let mut cells = Props::new();
        for (k, v) in props.iter() {
            let target = if payload(k) { &mut cells } else { &mut layout };
            target.push(k.reborrow(), v.reborrow());
        }
        Some(Self {
            layout,
            autofit: false,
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
        let number = self.cells.cell_number().map(numeric::parse).transpose()?;
        let date_1904 = source.workbook_ref().date_system() == xlsx::DateSystem::Excel1904;
        let array = array::existing(source, &cells)?;
        if array.is_some() && matches!(op.payload, Some(CellOperation::Retype(_))) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "replace the array with a value before converting its type",
            ));
        }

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
            let mut width = 0;
            for cell in group {
                let at = cell.address;
                let before = original.cell(at)?;
                // Removing an array also cleared equal cached follower values.
                let stored = before.stored().filter(|_| array.is_none());
                let mut date = op.date;
                let mut measured = None;
                let local = if number.is_some()
                    || self.autofit
                    || op.cell_type == Some(super::CellType::Date)
                {
                    original.input_format(at, format.is_some())?
                } else {
                    None
                };
                let mut code = if local.is_none()
                    && let Some(code) = format
                {
                    code.as_deref().unwrap_or("General")
                } else {
                    crate::view::sheet::display::xlsx(local.as_ref())
                };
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
                        let content = number.as_ref().filter(|_| code != "@").unwrap_or(content);
                        // Equal plain values keep rich runs unless the caller
                        // explicitly requests conversion to plain text.
                        if op.cell_type == Some(super::CellType::String)
                            || !matches!((content, stored), (Content::Value(v), Some(Cell::Value(old))) if v == old)
                        {
                            numeric::assign(&mut sheet, at, content)?;
                        }
                        if self.autofit
                            && let Content::Value(v) = content
                        {
                            measured = Some(Cell::Value(v.clone()));
                        }
                    },
                    Some(CellOperation::Rich(rich)) => {
                        sheet.set_rich_text(at, rich.clone())?;
                        if self.autofit {
                            measured = Some(Cell::Value(xlsx::Value::text(rich.text())));
                        }
                    },
                    Some(CellOperation::Retype(kind)) => {
                        if matches!(stored, Some(Cell::Formula(_))) {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "replace the formula with a value before converting its type",
                            ));
                        }
                        if matches!(stored, Some(Cell::Value(_))) {
                            date = super::retype(self.file, &mut sheet, at, *kind)
                                .map_err(|e| super::cell_type::spelled(&self.cells, e))?;
                            if self.autofit
                                && let xlsx::State::Cell { content, .. } = sheet.state(at)?
                            {
                                measured = Some(content);
                            }
                        }
                    },
                    None => unreachable!("a fill has a value, formula or type"),
                }
                if format.is_none()
                    && let Some(default) = date.and_then(|d| d.default_for(code))
                {
                    sheet.default_date_format(at, default)?;
                    code = default;
                }
                if let Some(cell) = measured {
                    let value = super::super::sheet::cached_value(&cell, code, date_1904);
                    width = width.max(crate::format::workbook::autofit::line_width(
                        &value, code, date_1904,
                    ));
                }
                // Column formatting updates existing records at commit. A new
                // cell would otherwise inherit the previous column default.
                if before.is_missing()
                    && let Some(code) = format
                    && matches!(
                        op.payload,
                        Some(CellOperation::Set(_) | CellOperation::Rich(_))
                    )
                {
                    sheet.number_format(at, code.as_deref())?;
                }
                // Column targets are consecutive, all ending on the same row.
                if self.autofit && at.row() == group[group.len() - 1].address.row() && width != 0 {
                    sheet
                        .column(at.column())?
                        .width((width + 2) as f64)?
                        .best_fit();
                    width = 0;
                }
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
        let total = cells.len().saturating_add(count);
        check_range_area(total, charge, limits).map_err(|e| {
            if total > limits.max_expanded_targets() {
                e.with_suggestion("select a smaller cell range, for example C2:C5000")
            } else {
                e
            }
        })?;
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
