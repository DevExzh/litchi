//! A new worksheet cache has one dictionary per column. BrtPCRRecord
//! therefore holds one four-byte shared-item index per field.
use super::wire;
use crate::package::error::{Error, Result};
use crate::package::pivot::{
    PivotCacheDateTime, PivotCacheRange, PivotCacheSharedItemsStats, PivotCacheWorksheetSource,
};
use crate::raw::{Encoder, Limits, kind};
use litchi_sheet::pivot::{
    Source,
    cache::{Item, SharedItemTypes},
};

#[inline(never)]
pub(crate) fn worksheet_cache(source: &Source, limits: Limits) -> Result<(Vec<u8>, Vec<u8>)> {
    let mut out = Encoder::new(Vec::new(), limits);
    let count = source.area.rows() - 1;
    // A saved worksheet cache always has a records relationship and no
    // refresh author. Reuse the payload buffer for the field dictionaries.
    let cache = source.definition();
    let mut payload = vec![
        cache.refreshed_version,
        cache.min_refreshable_version,
        cache.created_version,
        wire::DEF_SAVE_DATA | wire::DEF_ENABLE_REFRESH,
    ];
    if cache.refresh_on_load {
        payload[3] |= wire::DEF_REFRESH_ON_LOAD;
    }
    payload.extend_from_slice(&(-1i32).to_le_bytes());
    payload.extend_from_slice(&0f64.to_le_bytes());
    payload.push(wire::DEF_LOAD_REL_ID_RECORDS);
    payload.extend_from_slice(&count.to_le_bytes());
    wire::write_wide_string(&mut payload, "rId1");
    payload.extend_from_slice(&[0; 4]);
    out.write_record(kind::BEGIN_PIVOT_CACHE_DEF, &payload)?;
    out.write_record(kind::BEGIN_PCD_SOURCE, &[0; 8])?;
    let area = source.area;
    let range = PivotCacheWorksheetSource {
        named_range: cache.source_name.clone(),
        built_in_name: false,
        sheet_name: cache.source_worksheet.clone(),
        external_rel_id: None,
        range: cache.source_name.is_none().then_some(PivotCacheRange {
            first_row: area.start().row().get().cast_signed(),
            last_row: (area.end().0 - 1).cast_signed(),
            first_column: area.start().column().get().cast_signed(),
            last_column: (area.end().1 - 1).cast_signed(),
        }),
    };
    out.write_record(
        kind::BEGIN_PCDS_RANGE,
        &wire::worksheet_range_payload(&range)?,
    )?;
    out.write_record(kind::END_PCDS_RANGE, &[])?;
    out.write_record(kind::END_PCD_SOURCE, &[])?;
    out.write_record(kind::BEGIN_PCD_FIELDS, &area.columns().to_le_bytes())?;
    for (column, f) in cache.cache_fields.iter().enumerate() {
        // BrtBeginPCDField has no optional members for a local source.
        // SQL type, hierarchy, level and property count are all zero.
        payload.clear();
        payload.extend_from_slice(&wire::FIELD_SRC_FIELD.to_le_bytes());
        payload.extend_from_slice(&f.num_fmt_id.unwrap_or(0).to_le_bytes());
        payload.extend_from_slice(&[0; 14]);
        wire::write_wide_string(&mut payload, &f.name);
        out.write_record(kind::BEGIN_PCD_FIELD, &payload)?;
        let mut types = SharedItemTypes::default();
        for item in &f.shared_items {
            types.include(item);
        }
        let stats = PivotCacheSharedItemsStats {
            text_field: types.text || types.blank,
            non_dates: types.text || types.number || !types.date,
            date_in_field: types.date,
            has_text_item: types.text,
            has_blank_item: types.blank,
            mixed_types_ignoring_blanks: u8::from(types.number)
                + u8::from(types.date)
                + u8::from(types.text)
                > 1,
            numeric_field: types.number && !types.date,
            integer_field: types.integer && !types.date,
            has_long_text_item: types.long_text,
            item_count: u32::try_from(f.shared_items.len()).map_err(|_overflow| {
                Error::InvalidLength {
                    expected: u32::MAX as usize,
                    found: f.shared_items.len(),
                }
            })?,
            minimum: None,
            maximum: None,
        };
        out.write_record(
            kind::BEGIN_PCDF_ATBL,
            &wire::shared_items_stats_payload(&stats)?,
        )?;
        for (index, item) in f.shared_items.iter().enumerate() {
            payload.clear();
            let record = match item {
                Item::String(text) => {
                    Encoder::new(&mut payload, limits).write_wide_string(text)?;
                    kind::PCDI_STRING
                },
                Item::Number(n) => {
                    payload.extend_from_slice(&n.to_le_bytes());
                    kind::PCDI_NUMBER
                },
                Item::Missing => kind::PCDI_MISSING,
                Item::Boolean(b) => {
                    payload.push(u8::from(*b));
                    kind::PCDI_BOOLEAN
                },
                Item::Error(e) => {
                    payload.push(error_code(e)?.code());
                    kind::PCDI_ERROR
                },
                Item::DateTime(_) => {
                    let (year, month, day, hour, minute, second) = source
                        .member_date(column, index)
                        .ok_or(Error::InvalidFormat("missing pivot date serial"))?;
                    wire::write_date_time(
                        &mut payload,
                        &PivotCacheDateTime {
                            year,
                            month,
                            day,
                            hour,
                            minute,
                            second,
                        },
                    );
                    kind::PCDI_DATETIME
                },
                Item::Index(_) => return Err(Error::InvalidFormat("unexpected shared index")),
            };
            out.write_record(record, &payload)?;
        }
        out.write_record(kind::END_PCDF_ATBL, &[])?;
        out.write_record(kind::END_PCD_FIELD, &[])?;
    }
    out.write_record(kind::END_PCD_FIELDS, &[])?;
    out.write_record(kind::END_PIVOT_CACHE_DEF, &[])?;
    let mut rows = Encoder::new(Vec::new(), limits);
    rows.write_record(kind::BEGIN_PIVOT_CACHE_RECORDS, &count.to_le_bytes())?;
    for row in &source.records().records {
        payload.clear();
        for item in &row.values {
            let Item::Index(i) = item else {
                return Err(Error::InvalidFormat("expected shared index"));
            };
            payload.extend_from_slice(&i.to_le_bytes());
        }
        rows.write_record(kind::PCR_RECORD, &payload)?;
    }
    rows.write_record(kind::END_PIVOT_CACHE_RECORDS, &[])?;
    Ok((out.finish(), rows.finish()))
}

pub(crate) fn error_code(text: &str) -> Result<crate::cell_values::CellError> {
    use crate::cell_values::CellError;
    Ok(match text {
        "#NULL!" => CellError::Null,
        "#DIV/0!" => CellError::DivisionByZero,
        "#VALUE!" => CellError::Value,
        "#REF!" => CellError::Reference,
        "#NAME?" => CellError::Name,
        "#NUM!" => CellError::Number,
        "#N/A" => CellError::NotAvailable,
        "#GETTING_DATA" => CellError::GettingData,
        _ => {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "source",
                "unrecognized pivot error value",
            ));
        },
    })
}
