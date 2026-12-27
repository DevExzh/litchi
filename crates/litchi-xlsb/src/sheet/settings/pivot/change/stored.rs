//! Recover field settings before calculating new axis items from the current cells.
use super::{Create, Existing, Result, Settings, Staged, unsupported, view};
use crate::{
    Workbook,
    package::pivot::{PivotCacheDefinition, PivotCacheItemValue},
    raw::{Records, kind::*},
};
use litchi_ooxml_common::excel_key;
use litchi_opc::constants::relationship_type as rt;
use litchi_sheet::pivot::{
    AxisType, Layout,
    cache::Item,
    fields::{Field, Subtotal},
    identity,
    keep::{Keep, Kept, Measure},
};

// The final member is a BIFF12 wide string. Do not discard a trailing
// extension when regenerating a record with a different string length.
#[inline(never)]
fn ends_in_text(data: &[u8], at: usize) -> bool {
    litchi_core::binary::read_u32_le_at(data, at)
        .is_ok_and(|n| data.len() == (n as usize).saturating_mul(2).saturating_add(at + 4))
}

// Data rows, dictionaries and their statistics are derived from the source.
// The cache settings and any additional records are independent of those cells.
fn cache(stage: &Staged, old: &Existing, def: &PivotCacheDefinition) -> Result<()> {
    let part = stage.opc().get_part(&old.cache)?;
    let link = part
        .rels()
        .get("rId1")
        .filter(|r| {
            part.rels().len() == 1 && !r.is_external() && r.reltype() == rt::PIVOT_CACHE_RECORDS
        })
        .ok_or_else(|| unsupported("pivot cache requires a single records relationship"))?;
    let limits = stage.raw_limits();
    let mut records = Records::new(part.blob(), limits);
    while let Some(record) = records.step() {
        let r = record?;
        let b = r.payload();
        match r.kind() {
            BEGIN_PIVOT_CACHE_DEF
                if b.len() == 37
                    && b[..3] == [8, 3, 3]
                    && b[3] & !4 == 17
                    && b[4..8] == [255; 4]
                    && b[8..16] == [0; 8]
                    && b[16] == 2
                    && b[33..] == [0; 4]
                    && def.records_rel_id.as_deref() == Some("rId1") => {},
            BEGIN_PIVOT_CACHE_DEF => {
                return Err(unsupported(
                    "pivot cache has custom refresh or version settings",
                ));
            },
            BEGIN_PCD_SOURCE if b == [0; 8] => {},
            BEGIN_PCDS_RANGE if b.len() >= 3 && b[0] <= 1 && b[1] == 0 && b[2] & !2 == 0 => {},
            BEGIN_PCD_FIELDS if b.len() == 4 => {},
            BEGIN_PCD_FIELD if ends_in_text(b, 20) && b[..2] == [4, 0] && b[6..20] == [0; 14] => {},
            BEGIN_PCD_FIELD => {
                return Err(unsupported(
                    "pivot cache has a calculated field or field properties",
                ));
            },
            BEGIN_PCDF_ATBL if b.len() == 6 => {},
            PCDI_STRING if ends_in_text(b, 0) => {},
            PCDI_NUMBER | PCDI_DATETIME if b.len() == 8 => {},
            PCDI_BOOLEAN | PCDI_ERROR if b.len() == 1 => {},
            PCDI_MISSING if b.is_empty() => {},
            END_PCDS_RANGE | END_PCD_SOURCE | END_PCDF_ATBL | END_PCD_FIELD | END_PCD_FIELDS
            | END_PIVOT_CACHE_DEF
                if b.is_empty() => {},
            _ => {
                return Err(unsupported(
                    "pivot cache contains grouping, extensions or additional records",
                ));
            },
        }
    }
    let mut rows = Records::new(stage.blob(&link.target_partname()?)?, limits);
    while let Some(record) = rows.step() {
        let r = record?;
        match r.kind() {
            BEGIN_PIVOT_CACHE_RECORDS if r.len() == 4 => {},
            PCR_RECORD if r.len() == 4 * def.fields.len() => {},
            END_PIVOT_CACHE_RECORDS if r.is_empty() => {},
            _ => {
                return Err(unsupported(
                    "pivot cache records contain more than worksheet value indexes",
                ));
            },
        }
    }
    Ok(())
}

#[inline(never)]
fn member(value: &PivotCacheItemValue) -> Result<Box<str>> {
    use PivotCacheItemValue as V;
    let item = match value {
        V::Number(n) => Item::Number(*n),
        V::Boolean(b) => Item::Boolean(*b),
        V::Missing => Item::Missing,
        V::String(s) => Item::String(s.to_string()),
        V::Error(e) => Item::Error(
            crate::cell_values::CellError::from_code(*e as u8)?
                .as_str()
                .into(),
        ),
        V::DateTime(d) => Item::DateTime(format!(
            "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}",
            d.year, d.month, d.day, d.hour, d.minute, d.second
        )),
        V::Index(_) => return Err(unsupported("grouped pivot member")),
    };
    Ok(identity(&item, excel_key))
}

pub(super) fn read(
    stage: &Staged,
    book: &Workbook,
    old: &Existing,
    request: &mut Create,
    change: &Settings,
) -> Result<Keep> {
    let r = &old.report;
    let t = &r.table;
    if request.source.is_empty() {
        request.source = if let Some(name) = &t.source_name {
            name.clone()
        } else if let (Some(sheet), Some(area)) = (&t.source_sheet, &t.source_ref) {
            format!("'{}'!{area}", sheet.replace('\'', "''"))
        } else {
            return Err(unsupported("pivot requires a local worksheet source"));
        };
    }
    if r.repeat_labels && change.repeat_labels != Some(false) {
        return Err(unsupported(
            "turn off repeatLabels before changing pivot fields",
        ));
    }
    if r.settings.blank_rows == Some(true) && change.blank_rows != Some(false) {
        return Err(unsupported(
            "turn off blankRows before changing pivot fields",
        ));
    }
    if r.settings.layout == Some(Layout::Classic) {
        return Err(unsupported(
            "switch the classic pivot layout to tabular before changing fields",
        ));
    }
    let def = book
        .pivot_cache_definition(t.cache_id)
        .ok_or_else(|| unsupported("missing workbook pivot cache"))?;
    cache(stage, old, def)?;
    let mut keep = Keep {
        subtotal: r.settings.subtotals,
        ..Default::default()
    };
    let mut records = Records::new(stage.blob(&old.uri)?, stage.raw_limits());
    let mut fields = def.fields.iter();
    let mut column = None;
    let mut members = Vec::new();
    let mut seen = Vec::new();
    let mut data = t.data_fields.iter();
    while let Some(record) = records.step() {
        let record = record?;
        let b = record.payload();
        match record.kind() {
            BEGIN_SX_VIEW if b.len() >= 32 => {
                request.show_drill = Some(b[2] & 16 == 0);
                let layout = r.settings.layout;
                if b != view::root(
                    &t.name,
                    t.cache_id,
                    request,
                    layout == Some(Layout::Compact),
                    layout != Some(Layout::Tabular),
                )? {
                    return Err(unsupported(
                        "BrtBeginSXView has additional flags or captions",
                    ));
                }
            },
            BEGIN_SXVD if b.len() == 20 => {
                if b[8] & 128 != 0 && change.blank_rows != Some(false) {
                    return Err(unsupported(
                        "turn off blankRows before changing pivot fields",
                    ));
                }
                if b[0] & !15 != 0
                    || b[1] & !1 != 0
                    || b[2] != 0
                    || b[3] & !16 != 0
                    || b[8] & 63 != 31
                    || b[9..] != [129, 4, 0, 10, 0, 0, 0, 255, 255, 255, 255]
                {
                    return Err(unsupported(
                        "BrtBeginSXVD has custom field, sort or subtotal settings",
                    ));
                }
                let f = fields
                    .next()
                    .ok_or_else(|| unsupported("pivot field does not match the cache"))?;
                let axis = match b[0] & 7 {
                    1 => Some(AxisType::AxisRow),
                    2 => Some(AxisType::AxisCol),
                    4 => Some(AxisType::AxisPage),
                    _ => None,
                };
                let format = litchi_core::binary::read_u32_le_at(b, 4)?;
                if format != 0 && Some(format) != f.number_format {
                    return Err(unsupported("pivot field uses a custom number format"));
                }
                let field = Field {
                    axis,
                    default_subtotal: b[1] != 0,
                    num_fmt_id: (format != 0).then_some(format),
                    ..Default::default()
                };
                column = Some((f, field));
                seen.clear();
                seen.resize(f.shared_items.items.len(), false);
            },
            BEGIN_SXVI if b == [1, 0, 0, 255, 255, 255, 255] => {},
            BEGIN_SXVI if b.len() == 7 && b[..3] == [0; 3] => {
                let i = litchi_core::binary::read_u32_le_at(b, 3)? as usize;
                let Some((f, _)) = column.as_ref() else {
                    return Err(unsupported("pivot item outside its field"));
                };
                if seen.get_mut(i).is_none_or(|v| std::mem::replace(v, true)) {
                    return Err(unsupported("invalid or repeated pivot member"));
                }
                members.push(member(&f.shared_items.items[i].value)?);
            },
            BEGIN_SXVI => {
                return Err(unsupported(
                    "pivot field has hidden, collapsed or captioned items",
                ));
            },
            END_SXVD if b.is_empty() => {
                if let Some((f, field)) = column.take() {
                    if field.axis.is_some() && members.len() != seen.len() {
                        return Err(unsupported("pivot field has a partial item list"));
                    }
                    keep.fields.insert(
                        excel_key(&f.name),
                        Kept {
                            field,
                            members: std::mem::take(&mut members),
                        },
                    );
                }
            },
            BEGIN_SXPI if b.len() == 13 && b[4..] == [254, 0, 16, 0, 0, 0, 0, 0, 0] => {},
            BEGIN_SXPI => return Err(unsupported("pivot filter has a selection or a caption")),
            BEGIN_SXDI if ends_in_text(b, 25) && b[24] == 1 && b[8..20] == [0; 12] => {
                use Subtotal::*;
                static FUNCTIONS: &[Subtotal] = &[
                    Sum, Count, Average, Max, Min, Product, CountNums, StdDev, StdDevP, Var, VarP,
                ];
                let f = data
                    .next()
                    .ok_or_else(|| unsupported("pivot measure does not match its field"))?;
                let subtotal = FUNCTIONS
                    .iter()
                    .find(|s| s.to_pivot_value_function() == f.function)
                    .ok_or_else(|| unsupported("custom pivot aggregate"))?;
                keep.measures.push(Measure {
                    field: excel_key(&f.field_name),
                    subtotal: *subtotal,
                    caption: f.display_name.clone(),
                    number_format: r.number_formats.get(keep.measures.len()).copied().flatten(),
                    style: None,
                });
            },
            BEGIN_SXDI => return Err(unsupported("pivot measure uses a custom value display")),
            FRT_BEGIN if b == [2, 14, 0, 0] && column.is_some() => {
                let labels = records.step().transpose()?;
                let end = records.step().transpose()?;
                if !labels.is_some_and(|v| {
                    v.kind() == SXVD14
                        && v.len() == 12
                        && v.payload()[..4] == [0; 4]
                        && v.payload()[8..] == [0; 4]
                }) || !end.is_some_and(|v| v.kind() == FRT_END && v.is_empty())
                {
                    return Err(unsupported("unrecognized pivot field extension"));
                }
            },
            BEGIN_SX_LOCATION if b.len() == 36 => {},
            BEGIN_SXVDS | BEGIN_SXVIS | BEGIN_SXLI_RWS | BEGIN_SXLI_COLS | BEGIN_SXPIS
            | BEGIN_SXDIS
                if b.len() == 4 => {},
            BEGIN_ISXVD_RWS | BEGIN_ISXVD_COLS | BEGIN_ISXVIS if b.len().is_multiple_of(4) => {},
            BEGIN_SXLI if b.len() == 12 => {},
            TABLE_STYLE_CLIENT
                if ends_in_text(b, 2)
                    && b[0] & !62 == 0
                    && b[1] == 0
                    && r.settings.style.name.is_some() => {},
            END_SX_LOCATION | END_SXVDS | END_SXVIS | END_SXVI | END_ISXVD_RWS | END_ISXVD_COLS
            | END_SXLI_RWS | END_SXLI_COLS | END_SXLI | END_ISXVIS | END_SXPIS | END_SXPI
            | END_SXDIS | END_SXDI | END_SX_VIEW
                if b.is_empty() => {},
            BEGIN_SXVD => {
                return Err(unsupported(
                    "BrtBeginSXVD contains a field caption or extra field properties",
                ));
            },
            TABLE_STYLE_CLIENT => {
                return Err(unsupported(
                    "pivot style contains extra flags or an unrecognized name",
                ));
            },
            _ => {
                return Err(crate::package::error::Error::PivotContent(
                    "source",
                    format!(
                        "pivot view record {} cannot be preserved when changing fields",
                        record.kind().get()
                    ),
                ));
            },
        }
    }
    if r.settings.style.name.is_none() {
        return Err(unsupported("pivot table has no named style"));
    }
    Ok(keep)
}
