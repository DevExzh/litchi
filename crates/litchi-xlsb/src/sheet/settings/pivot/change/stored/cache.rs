//! Which contents of a stored cache a new cache reproduces or no longer needs.
use super::{bookkeeping, ends_in_text, lost};
use crate::{
    package::pivot::PivotCacheDefinition,
    raw::{Records, kind::*},
    sheet::settings::pivot::{Result, Staged, parts, remove::Existing, unsupported},
};
use litchi_opc::constants::relationship_type as rt;

/// Data rows, dictionaries and their statistics are derived from the source.
/// The author and time of the last refresh, versions and revision marks only
/// describe how the present cache came about. All other content is refused.
pub(super) fn check(stage: &Staged, old: &Existing, def: &PivotCacheDefinition) -> Result<()> {
    let part = stage.opc().get_part(&old.cache)?;
    let link = def
        .records_rel_id
        .as_deref()
        .and_then(|id| part.rels().get(id))
        .filter(|r| {
            part.rels().len() == 1
                && !r.is_external()
                && matches!(
                    r.reltype(),
                    rt::PIVOT_CACHE_RECORDS | rt::STRICT_PIVOT_CACHE_RECORDS
                )
        })
        .ok_or_else(|| unsupported("pivot cache requires a single records relationship"))?;
    if let Some(what) = setting(def) {
        return Err(lost(what));
    }
    for field in &def.fields {
        if let Some(what) = property(field) {
            return Err(lost(format!("{what} \"{}\"", field.name)));
        }
    }

    let limits = stage.raw_limits();
    let mut records = Records::new(part.blob(), limits);
    while let Some(record) = records.step() {
        let r = record?;
        match r.kind() {
            BEGIN_PIVOT_CACHE_DEF
            | BEGIN_PCD_SOURCE
            | BEGIN_PCDS_RANGE
            | BEGIN_PCD_FIELDS
            | BEGIN_PCDF_ATBL
            | BEGIN_PCDI_RUN
            | PCDI_STRING
            | PCDI_NUMBER
            | PCDI_DATETIME
            | PCDI_BOOLEAN
            | PCDI_ERROR
            | PCDI_MISSING
            | PCDIA_STRING
            | PCDIA_NUMBER
            | PCDIA_DATETIME
            | PCDIA_BOOLEAN
            | PCDIA_ERROR
            | PCDIA_MISSING => {},
            BEGIN_PCD_FIELD if ends_in_text(r.payload(), 20) => {},
            // The definition has the settings of this extension. A slicer or
            // a timeline that uses its number prevents a new cache.
            FRT_BEGIN if r.payload() == [2, 14, 0, 0] => {
                for (kind, len) in [(BEGIN_PCD14, 9), (END_PCD14, 0), (FRT_END, 0)] {
                    if !records
                        .step()
                        .transpose()?
                        .is_some_and(|r| r.kind() == kind && r.len() == len)
                    {
                        return Err(lost("an unknown extension of the pivot cache"));
                    }
                }
            },
            END_PCDS_RANGE | END_PCD_SOURCE | END_PCDI_RUN | END_PCDF_ATBL | END_PCD_FIELD
            | END_PCD_FIELDS | END_PIVOT_CACHE_DEF
                if r.is_empty() => {},
            _ if bookkeeping(&r, &mut records)? => {},
            BEGIN_P_NAMES => return Err(lost("calculated items or fields")),
            BEGIN_PCD_CALC_ITEMS => return Err(lost("calculated items")),
            BEGIN_PCDS_CONSOL => return Err(lost("a source of several ranges")),
            kind => return Err(lost(format!("the pivot cache record {}", kind.get()))),
        }
    }

    let rows = stage.opc().get_part(&link.target_partname()?)?;
    if rows.content_type() != parts::ROWS || !rows.rels().is_empty() {
        return Err(lost("attachments of the pivot cache records"));
    }
    let mut records = Records::new(rows.blob(), limits);
    while let Some(record) = records.step() {
        let r = record?;
        match r.kind() {
            BEGIN_PIVOT_CACHE_RECORDS
            | PCR_RECORD
            | PCR_RECORD_DT
            | PCDI_STRING
            | PCDI_NUMBER
            | PCDI_DATETIME
            | PCDI_BOOLEAN
            | PCDI_ERROR
            | PCDI_MISSING
            | PCDI_INDEX
            | END_PIVOT_CACHE_RECORDS => {},
            _ if bookkeeping(&r, &mut records)? => {},
            kind => {
                return Err(lost(format!(
                    "the record {} of the pivot cache rows",
                    kind.get()
                )));
            },
        }
    }
    Ok(())
}

/// The first setting of a cache that a new one would not have.
#[inline(never)]
fn setting(def: &PivotCacheDefinition) -> Option<&'static str> {
    let ext = def.ext14.as_ref();
    let range = def.source.as_ref().and_then(|s| s.worksheet.as_ref());
    [
        (
            range.is_none_or(|r| r.built_in_name || r.external_rel_id.is_some()),
            "a source that is not a worksheet range of this workbook",
        ),
        (
            !def.save_data,
            "the setting not to save the source data with the file",
        ),
        (!def.enable_refresh, "the setting that prevents a refresh"),
        (
            def.optimize_cache,
            "the setting to optimize the memory use of the cache",
        ),
        (def.background_query, "a refresh in the background"),
        (
            def.ghost_items_max != -1,
            "the number of deleted items to retain",
        ),
        (
            def.cube_functions
                || def.support_subquery
                || def.support_attrib_drill
                || ext.is_some_and(|e| {
                    e.slicer_data
                        || e.server_support_subquery_calc_mem
                        || e.server_support_subquery_non_visual
                        || e.server_support_add_calc_mems
                }),
            "settings of a data cube",
        ),
    ]
    .into_iter()
    .find_map(|(set, what)| set.then_some(what))
}

/// The first property of a cache field that a new one would not have.
#[inline(never)]
fn property(field: &crate::package::pivot::PivotCacheField) -> Option<&'static str> {
    let info = || {
        field
            .shared_items
            .items
            .iter()
            .filter_map(|i| i.additional.as_ref())
    };
    [
        (field.grouping.is_some(), "the grouping of the field"),
        (
            field.formula.is_some() || !field.source_field,
            "the calculated field",
        ),
        (
            field.caption.is_some(),
            "the caption in the pivot cache of the field",
        ),
        (
            info().any(|i| i.calculated),
            "a calculated item of the field",
        ),
        (
            info().any(|i| i.caption.is_some() || !i.member_property_items.is_empty()),
            "a renamed item of the field",
        ),
        (
            field.sql_type != 0
                || field.hierarchy_index != 0
                || field.level != 0
                || !field.member_property_fields.is_empty()
                || field.member_property_name.is_some()
                || field.server_based
                || field.cant_get_unique_items
                || field.olap_member_property_field
                || field.ignore,
            "database settings of the field",
        ),
    ]
    .into_iter()
    .find_map(|(set, what)| set.then_some(what))
}
