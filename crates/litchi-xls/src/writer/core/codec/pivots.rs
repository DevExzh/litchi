use super::super::model::{validate_pivot_table_axes, validate_pivot_table_config};
use super::super::{
    Builder, CellPos, CellValue, PivotCacheValue, PivotCellXfRole, PivotFieldConfig,
    PivotTableConfig, WritableCell, WritablePivotDataItem, WritablePivotField, WritablePivotItem,
    WritablePivotTable,
};
use crate::error::{Error, Result};
use crate::pivot_table::{
    MAX_PIVOT_EXTENSION_BYTES, MAX_PIVOT_FIELDS, MAX_PIVOT_ITEMS, MAX_PIVOT_VIEWS_PER_SHEET,
};
use crate::writer::formatting::MAX_XF_RECORDS_WITH_XFCRC;

/// Refuses a pivot table litchi's reader would refuse to read back: more
/// fields or items than it reads in one view, more views than it reads on
/// one worksheet, or an output range that overlaps another view's.
fn check_reader_bounds(
    worksheet: &super::super::WritableWorksheet,
    config: &PivotTableConfig,
) -> Result<()> {
    if config.fields.len() > MAX_PIVOT_FIELDS {
        return Err(Error::TooMany {
            collection: "PivotTable fields",
            limit: MAX_PIVOT_FIELDS,
        });
    }
    if config
        .fields
        .iter()
        .map(|field| field.items.len())
        .sum::<usize>()
        > MAX_PIVOT_ITEMS
    {
        return Err(Error::TooMany {
            collection: "PivotTable items",
            limit: MAX_PIVOT_ITEMS,
        });
    }
    if worksheet.pivot_tables.len() >= MAX_PIVOT_VIEWS_PER_SHEET {
        return Err(Error::TooMany {
            collection: "PivotTable views of a worksheet",
            limit: MAX_PIVOT_VIEWS_PER_SHEET,
        });
    }
    if worksheet.pivot_tables.iter().any(|existing| {
        config.first_row <= existing.last_row
            && existing.first_row <= config.last_row
            && config.first_col <= existing.last_col
            && existing.first_col <= config.last_col
    }) {
        return Err(Error::InvalidData(
            "PivotTable output range overlaps another PivotTable on the worksheet".to_string(),
        ));
    }
    Ok(())
}

/// Refuses a view whose `QsiSXTag`, `SXViewEx9` and `SXAddl` payloads pass
/// the bytes litchi's reader reads for one view.
fn check_view_extension_bytes(view: &[u8]) -> Result<()> {
    let mut offset = 0;
    let mut extension_bytes = 0usize;
    while let Some(header) = view.get(offset..offset + 4) {
        let kind = u16::from_le_bytes([header[0], header[1]]);
        let len = usize::from(u16::from_le_bytes([header[2], header[3]]));
        if matches!(kind, 0x0802 | 0x0810 | 0x0864) {
            extension_bytes += len;
        }
        offset += 4 + len;
    }
    if extension_bytes > MAX_PIVOT_EXTENSION_BYTES {
        return Err(Error::RecordTooLong {
            record: "PivotTable view extension (QsiSXTag, SXViewEx9 and SXAddl)",
            bytes: extension_bytes,
            limit: MAX_PIVOT_EXTENSION_BYTES,
        });
    }
    Ok(())
}

impl Builder {
    /// Add a pivot table definition to a worksheet.
    ///
    /// This writes the SX* record family (SXVS, SXVIEW, SXVD, SXVI, SXDI,
    /// SXPI) to the worksheet stream. The pivot table must be fully
    /// configured before calling this method.
    ///
    /// # Arguments
    ///
    /// * `sheet` — worksheet index (0-based)
    /// * `config` — pivot table configuration (see [`PivotTableConfig`])
    /// # Errors
    ///
    /// Refuses, before changing the writer, a configuration whose ranges,
    /// fields or cache rows are inconsistent, including a field axis that is
    /// not a valid `SXAxis` value, a field on the data axis that no data item
    /// uses, or a data axis other than none, row, column, page or data
    /// ([`Error::InvalidData`]); a string longer than its
    /// record's `cch` allows, counted in UTF-16 code units
    /// ([`Error::StringTooLong`]: the table name 255, the data field name
    /// 254, a field name 255, an item name 254, a data item name 255, a
    /// cache field name 255, and a cache string item as many as one
    /// `SXString` record holds — 8,221 when ASCII, 4,110 otherwise); an empty
    /// data field name or field name, or a source worksheet name BIFF8 cannot
    /// store ([`Error::InvalidData`]); and a pivot table in a workbook whose XF
    /// table would pass the 4050 records its `XFCRC` record counts
    /// ([`Error::TooMany`]).
    pub fn add_pivot_table(&mut self, sheet: usize, config: PivotTableConfig) -> Result<()> {
        validate_pivot_table_config(&config)?;
        let worksheet = self
            .worksheets
            .get(sheet)
            .ok_or_else(|| Error::WorksheetNotFound(format!("Sheet {sheet}")))?;
        let has_pivot_tables = self
            .worksheets
            .iter()
            .any(|worksheet| !worksheet.pivot_tables.is_empty());
        let additional_internal_references = usize::from(
            !self.worksheets.is_empty()
                && self.defined_names.is_empty()
                && self.defined_name_records.is_empty()
                && !has_pivot_tables,
        );
        self.check_external_reference_capacity(additional_internal_references, 0, 0, 0)?;
        // A pivot table writes an XFCRC record, which counts at most 4050 XF
        // records, including the three pivot XFs this adds.
        if self.fmt.xf_record_count_with(0, true) > MAX_XF_RECORDS_WITH_XFCRC {
            return Err(super::workbook::xfcrc_capacity_error());
        }
        check_reader_bounds(worksheet, &config)?;
        validate_pivot_table_axes(&config)?;

        // Generate pivot output cells BEFORE consuming config.fields / config.data_items.
        // Excel validates that DIMENSIONS and cell content are consistent with the
        // pivot table definition; missing cells cause a "corrupt file" repair dialog.
        let output_cells = Self::generate_pivot_output_cells(&config)?;

        let fields: Vec<WritablePivotField> = config
            .fields
            .into_iter()
            .map(|f| {
                let mut items: Vec<WritablePivotItem> = f
                    .items
                    .into_iter()
                    .map(|i| WritablePivotItem {
                        item_type: i.item_type,
                        flags: i.flags,
                        cache_index: i.cache_index,
                        name: i.name,
                    })
                    .collect();

                // Sort data items (item_type=0x0000) alphabetically by their
                // cache label to match Excel's default SXVI ordering.  Non-data
                // items (subtotals etc.) stay at the end.
                let data_end = items
                    .iter()
                    .position(|i| i.item_type != 0x0000)
                    .unwrap_or(items.len());
                items[..data_end].sort_unstable_by(|a, b| {
                    let al = f
                        .cache_items
                        .get(a.cache_index as usize)
                        .map(crate::PivotCacheItem::display_text)
                        .unwrap_or_default();
                    let bl = f
                        .cache_items
                        .get(b.cache_index as usize)
                        .map(crate::PivotCacheItem::display_text)
                        .unwrap_or_default();
                    al.cmp(&bl)
                });

                WritablePivotField {
                    axis: f.axis,
                    subtotal_count: f.subtotal_count,
                    subtotal_flags: f.subtotal_flags,
                    items,
                    name: f.name,
                    cache_name: f.cache_name,
                    cache_items: f.cache_items,
                    is_numeric: f.is_numeric,
                    grouping: f.grouping,
                }
            })
            .collect();

        let data_items: Vec<WritablePivotDataItem> = config
            .data_items
            .into_iter()
            .map(|d| WritablePivotDataItem {
                source_field_index: d.source_field_index,
                function: d.function,
                display_format: d.display_format,
                base_field_index: d.base_field_index,
                base_item_index: d.base_item_index,
                num_format_index: d.num_format_index,
                name: d.name,
            })
            .collect();

        let table = WritablePivotTable {
            name: config.name,
            source_type: config.source_type,
            source_sheet_name: config.source_sheet_name,
            source_first_row: config.source_first_row,
            source_last_row: config.source_last_row,
            source_first_col: config.source_first_col,
            source_last_col: config.source_last_col,
            first_row: config.first_row,
            last_row: config.last_row,
            first_col: config.first_col,
            last_col: config.last_col,
            first_header_row: config.first_header_row,
            first_data_row: config.first_data_row,
            first_data_col: config.first_data_col,
            data_field_name: config.data_field_name,
            data_axis: config.data_axis,
            data_position: config.data_position,
            fields,
            data_items,
            page_entries: config.page_entries,
            source_data: config.source_data,
        };
        // The workbook write emits the view and the cache with these calls;
        // running them now refuses a table no record can hold before anything
        // changes, since no API removes a pivot table.
        let mut view = Vec::new();
        crate::writer::core::stream::write_pivot_table_view(&mut view, &table, 0, false)?;
        check_view_extension_bytes(&view)?;
        crate::writer::core::stream::write_pivot_cache(&mut std::io::sink(), &table, 1)?;

        let worksheet = self
            .worksheets
            .get_mut(sheet)
            .ok_or_else(|| Error::WorksheetNotFound(format!("Sheet {sheet}")))?;
        for cell in output_cells {
            worksheet.add_cell(cell);
        }
        worksheet.add_pivot_table(table);
        self.fmt.enable_pivot_xfs();

        Ok(())
    }

    /// Generate the cell data that Excel expects in the SXVIEW output area.
    ///
    /// The layout (for a single row-field, single col-field, single page-field,
    /// single data-field configuration) is:
    ///
    /// ```text
    /// (first_row-2, 0)       : page field name    (first_row-2, 1)       : "(All)"
    /// (first_row,   0)       : data item name      (first_row, first_data_col): "Column Labels"
    /// (first_header_row, 0)  : "Row Labels"        (fhr, fdc+j)           : col item names …
    /// (first_data_row+i, 0)  : row item name       (fdr+i, fdc+j)         : aggregated value
    /// (last_row, 0)          : "Grand Total"        (lr, fdc+j)            : column totals
    /// ```
    fn generate_pivot_output_cells(cfg: &PivotTableConfig) -> Result<Vec<WritableCell>> {
        // Identify fields per axis.
        let row_field = cfg
            .fields
            .iter()
            .find(|f| on_axis(f.axis, crate::PivotAxis::Row));
        let col_field = cfg
            .fields
            .iter()
            .find(|f| on_axis(f.axis, crate::PivotAxis::Column));
        let page_field = cfg
            .fields
            .iter()
            .find(|f| on_axis(f.axis, crate::PivotAxis::Page));

        let data_item = cfg.data_items.first();

        // Helper: find the field index for a given field by cache_name.
        let field_idx_of =
            |name: &str| -> Option<usize> { cfg.fields.iter().position(|f| f.cache_name == name) };

        // Collect row/col item labels from cache_items, sorted alphabetically
        // to match Excel's default SXVI ordering.  Also build a mapping from
        // cache_index → sorted position so the aggregation grid uses the same
        // order as the output rows/columns.
        let (row_items, row_cache_to_sorted) = Self::sorted_cache_items(row_field);
        let (col_items, col_cache_to_sorted) = Self::sorted_cache_items(col_field);

        let fr = cfg.first_row;
        let fhr = cfg.first_header_row;
        let fdr = cfg.first_data_row;
        let fdc = cfg.first_data_col;
        let lr = cfg.last_row;
        let lc = cfg.last_col;
        let fc = cfg.first_col;

        let offset = |base: u16, amount: usize| -> Result<u16> {
            let amount = u16::try_from(amount).map_err(|_error| {
                Error::InvalidCellReference("PivotTable output exceeds the BIFF8 grid".to_string())
            })?;
            base.checked_add(amount).ok_or_else(|| {
                Error::InvalidCellReference("PivotTable output exceeds the BIFF8 grid".to_string())
            })
        };
        let mut staged = Vec::new();
        let mut add = |row: u16,
                       col: u16,
                       value: CellValue,
                       pivot_xf_role: Option<PivotCellXfRole>|
         -> Result<()> {
            staged.push(WritableCell::new(
                CellPos::try_new(u32::from(row), col)?,
                value,
                0,
                pivot_xf_role,
            ));
            Ok(())
        };

        // --- Page field area (above SXVIEW range) ---
        if let Some(pf) = page_field {
            let page_row = fr.saturating_sub(2);
            add(
                page_row,
                0,
                CellValue::String(pf.cache_name.clone()),
                Some(PivotCellXfRole::HeaderAccent),
            )?;
            add(
                page_row,
                1,
                CellValue::String("(All)".to_string()),
                Some(PivotCellXfRole::HeaderPlain),
            )?;
        }

        // --- Row at first_row: data item name + "Column Labels" ---
        if let Some(di) = data_item {
            add(
                fr,
                fc,
                CellValue::String(di.name.clone()),
                Some(PivotCellXfRole::HeaderAccent),
            )?;
        }
        if col_field.is_some() {
            add(
                fr,
                fdc,
                CellValue::String("Column Labels".to_string()),
                Some(PivotCellXfRole::HeaderAccent),
            )?;
        }

        // --- Row at first_header_row: "Row Labels" + column item names + "Grand Total" ---
        add(
            fhr,
            fc,
            CellValue::String("Row Labels".to_string()),
            Some(PivotCellXfRole::HeaderAccent),
        )?;
        for (j, ci) in col_items.iter().enumerate() {
            add(
                fhr,
                offset(fdc, j)?,
                CellValue::String(ci.clone()),
                Some(PivotCellXfRole::HeaderPlain),
            )?;
        }
        add(
            fhr,
            lc,
            CellValue::String("Grand Total".to_string()),
            Some(PivotCellXfRole::HeaderPlain),
        )?;

        // --- Compute aggregated values from source_data ---
        let row_fi = row_field.and_then(|f| field_idx_of(&f.cache_name));
        let col_fi = col_field.and_then(|f| field_idx_of(&f.cache_name));
        let data_fi = data_item.map(|di| di.source_field_index as usize);

        let nr = row_items.len();
        let nc = col_items.len();
        let mut grid = vec![vec![0.0f64; nc]; nr];
        let mut row_totals = vec![0.0f64; nr];
        let mut col_totals = vec![0.0f64; nc];
        let mut grand_total = 0.0f64;

        for row_data in &cfg.source_data {
            // Map cache indices through the sorted permutation so that
            // grid positions match the alphabetically-sorted output.
            let ri = row_fi.and_then(|fi| match row_data.get(fi) {
                Some(PivotCacheValue::StringIndex(idx)) => {
                    row_cache_to_sorted.get(*idx as usize).copied()
                },
                _ => None,
            });
            let ci = col_fi.and_then(|fi| match row_data.get(fi) {
                Some(PivotCacheValue::StringIndex(idx)) => {
                    col_cache_to_sorted.get(*idx as usize).copied()
                },
                _ => None,
            });
            let val = data_fi.and_then(|fi| match row_data.get(fi) {
                Some(PivotCacheValue::Number(v)) => Some(*v),
                _ => None,
            });

            if let (Some(ri), Some(ci), Some(val)) = (ri, ci, val)
                && ri < nr
                && ci < nc
            {
                grid[ri][ci] += val;
                row_totals[ri] += val;
                col_totals[ci] += val;
                grand_total += val;
            }
        }

        // --- Data rows ---
        for (i, (ri_name, row_total)) in row_items.iter().zip(row_totals.iter()).enumerate() {
            let r = offset(fdr, i)?;
            add(
                r,
                fc,
                CellValue::String(ri_name.clone()),
                Some(PivotCellXfRole::RowLabel),
            )?;
            for (j, cell_val) in grid[i].iter().enumerate() {
                add(
                    r,
                    offset(fdc, j)?,
                    CellValue::Number(*cell_val),
                    Some(PivotCellXfRole::Value),
                )?;
            }
            add(
                r,
                lc,
                CellValue::Number(*row_total),
                Some(PivotCellXfRole::Value),
            )?;
        }

        // --- Grand total row ---
        add(
            lr,
            fc,
            CellValue::String("Grand Total".to_string()),
            Some(PivotCellXfRole::RowLabel),
        )?;
        for (j, col_total) in col_totals.iter().enumerate() {
            add(
                lr,
                offset(fdc, j)?,
                CellValue::Number(*col_total),
                Some(PivotCellXfRole::Value),
            )?;
        }
        add(
            lr,
            lc,
            CellValue::Number(grand_total),
            Some(PivotCellXfRole::Value),
        )?;
        Ok(staged)
    }

    /// Sort a field's cache items alphabetically and return the sorted labels
    /// plus a mapping from original cache index to sorted position.
    ///
    /// Returns `(sorted_labels, cache_to_sorted)` where `cache_to_sorted[i]`
    /// gives the position of original cache item `i` in the sorted output.
    fn sorted_cache_items(field: Option<&PivotFieldConfig>) -> (Vec<String>, Vec<usize>) {
        let Some(f) = field else {
            return (Vec::new(), Vec::new());
        };

        // Build (original_index, label) pairs and sort by label.
        let mut indexed: Vec<(usize, String)> = f
            .cache_items
            .iter()
            .enumerate()
            .map(|(i, item)| (i, item.display_text()))
            .collect();
        indexed.sort_unstable_by(|a, b| a.1.cmp(&b.1));

        let sorted_labels: Vec<String> = indexed.iter().map(|(_, value)| value.clone()).collect();

        // cache_to_sorted[original_cache_idx] = position in sorted output
        let mut cache_to_sorted = vec![0usize; f.cache_items.len()];
        for (sorted_pos, (orig_idx, _)) in indexed.iter().enumerate() {
            cache_to_sorted[*orig_idx] = sorted_pos;
        }

        (sorted_labels, cache_to_sorted)
    }
}

/// Whether a field's `SXAxis` bits place it on `placement`, with or without
/// the data bit.
fn on_axis(bits: u16, placement: crate::PivotAxis) -> bool {
    crate::PivotAxis::from_u16(bits).is_ok_and(|axis| axis.placement() == placement)
}
