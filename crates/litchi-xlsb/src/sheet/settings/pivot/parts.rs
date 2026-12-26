//! Attach the view to its worksheet and register its shared cache in workbook.bin.
use super::{Error, Result, Staged};
use crate::{
    Workbook,
    part_edit::splice,
    raw::{Encoder, Records, kind},
    workbook::pivots::CACHE_TYPE,
};
use litchi_opc::{BlobPart, PackURI, constants::relationship_type as rt};
use litchi_sheet::pivot::Source;

pub(super) const ROWS: &str = "application/vnd.ms-excel.pivotCacheRecords";
pub(super) const TABLE: &str = "application/vnd.ms-excel.pivotTable";

fn add(stage: &mut Staged, prefix: &str, ty: &str, data: Vec<u8>) -> Result<PackURI> {
    let uri = stage.free_name(prefix, ".bin")?;
    stage.add_part(BlobPart::new(uri.clone(), ty.into(), data))?;
    Ok(uri)
}

pub(super) fn link(stage: &mut Staged, from: &PackURI, to: &PackURI, ty: &str) -> Result<String> {
    let id = stage
        .opc_mut()?
        .get_part_mut(from)?
        .relate_to(&to.relative_ref(from.base_uri()), ty);
    stage.touch(from);
    Ok(id)
}

pub(super) fn table(
    stage: &mut Staged,
    sheet: &PackURI,
    cache: &PackURI,
    view: Vec<u8>,
) -> Result<usize> {
    let uri = add(stage, "/xl/pivotTables/pivotTable", TABLE, view)?;
    link(stage, &uri, cache, rt::PIVOT_CACHE_DEFINITION)?;
    link(stage, sheet, &uri, rt::PIVOT_TABLE)?;
    let tables = crate::workbook::pivots::tables(stage.opc().get_part(sheet)?.rels())?;
    tables
        .iter()
        .position(|u| *u == uri)
        .ok_or(Error::InvalidFormat("missing pivot relationship"))
}

pub(super) fn cache(stage: &mut Staged, source: &Source) -> Result<(u32, PackURI)> {
    let limits = stage.raw_limits();
    let (definition, rows) = crate::package::pivot::write::worksheet_cache(source, limits)?;
    let workbook = stage.opc().main_document_part()?;
    let mut id = 0;
    for (existing, rid) in Workbook::parse_pivot_cache_ids(workbook.blob(), limits)? {
        id = id.max(existing);
        if let Some(link) = workbook.rels().get(&rid)
            && !link.is_external()
            && link.reltype() == rt::PIVOT_CACHE_DEFINITION
        {
            let uri = link.target_partname()?;
            let part = stage.opc().get_part(&uri)?;
            if part.content_type() == CACHE_TYPE
                && part.blob() == definition
                && let Some(saved) = part.rels().get("rId1")
                && !saved.is_external()
                && saved.reltype() == rt::PIVOT_CACHE_RECORDS
                && stage.blob(&saved.target_partname()?)? == rows
            {
                return Ok((existing, uri));
            }
        }
    }
    let id = id
        .checked_add(1)
        .ok_or(Error::InvalidFormat("no available cache id"))?;
    let owner = workbook.partname().clone();
    let uri = add(
        stage,
        "/xl/pivotCache/pivotCacheDefinition",
        CACHE_TYPE,
        definition,
    )?;
    let records = add(stage, "/xl/pivotCache/pivotCacheRecords", ROWS, rows)?;
    link(stage, &uri, &records, rt::PIVOT_CACHE_RECORDS)?;
    let rid = link(stage, &owner, &uri, rt::PIVOT_CACHE_DEFINITION)?;
    let old = stage.blob(&owner)?;
    // BrtBeginPivotCacheIDs follows calculation settings and precedes
    // recovery and future records. Append inside an existing collection.
    let mut at = None;
    let mut present = false;
    let mut records = Records::new(old, limits);
    while let Some(record) = records.next() {
        let r = record?;
        match r.kind() {
            kind::END_PIVOT_CACHE_IDS => {
                at = Some(r.offset());
                present = true;
                break;
            },
            kind::END_BUNDLE_SHS | kind::END_EXTERNALS | kind::NAME | kind::CALC_PROP => {
                at = Some(records.offset())
            },
            _ => {},
        }
    }
    let at = at.ok_or(Error::InvalidFormat("no workbook cache slot"))?;
    let mut out = Encoder::new(Vec::new(), limits);
    if !present {
        out.write_record(kind::BEGIN_PIVOT_CACHE_IDS, &[])?;
    }
    let mut payload = id.to_le_bytes().to_vec();
    Encoder::new(&mut payload, limits).write_wide_string(&rid)?;
    out.write_record(kind::BEGIN_PIVOT_CACHE_ID, &payload)?;
    out.write_record(kind::END_PIVOT_CACHE_ID, &[])?;
    if !present {
        out.write_record(kind::END_PIVOT_CACHE_IDS, &[])?;
    }
    stage.replace_blob(&owner, splice(old, at..at, &out.finish()))?;
    Ok((id, uri))
}
