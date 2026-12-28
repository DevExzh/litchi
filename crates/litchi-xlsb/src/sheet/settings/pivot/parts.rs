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
    // [MS-XLSB] 2.1.7.61 places the cache list after BrtOleSize and all
    // BrtUserBookView records. Append inside an existing collection.
    let mut at = None;
    let mut present = false;
    let mut records = Records::new(old, limits);
    let mut depth = 0usize;
    while let Some(record) = records.step() {
        let r = record?;
        match r.kind() {
            kind::AC_BEGIN | kind::FRT_BEGIN => depth += 1,
            kind::AC_END | kind::FRT_END => depth = depth.saturating_sub(1),
            _ if depth != 0 => {},
            kind::END_PIVOT_CACHE_IDS => {
                at = Some(r.offset());
                present = true;
                break;
            },
            kind::END_BUNDLE_SHS
            | kind::END_FN_GROUP
            | kind::END_EXTERNALS
            | kind::NAME
            | kind::CALC_PROP
            | kind::OLE_SIZE
            | kind::USER_BOOK_VIEW => at = Some(records.offset()),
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::{Kind, Limits};
    use litchi_sheet::pivot::{Input, cache::Item};

    #[test]
    fn cache_list_follows_function_groups_ole_size_and_all_custom_views() {
        let mut input = Input::new(
            0,
            litchi_sheet::Rect::from_a1("A1:A2").unwrap(),
            Some("Sheet1".into()),
            None,
            false,
            litchi_ooxml_common::excel_key,
        )
        .unwrap();
        input.item(Item::String("N".into())).unwrap();
        input.item(Item::Number(1.0)).unwrap();
        let source = input.finish().unwrap();
        let view = Kind::new(397).unwrap();
        for tail in [
            vec![kind::END_FN_GROUP],
            vec![kind::CALC_PROP, kind::OLE_SIZE],
            vec![kind::CALC_PROP, view, view],
        ] {
            let mut stage = Staged::of_package(&crate::Package::new().unwrap()).unwrap();
            let owner = stage.opc().main_document_part().unwrap().partname().clone();
            let mut data = Encoder::new(Vec::new(), Limits::DEFAULT);
            data.write_record(kind::END_BUNDLE_SHS, &[]).unwrap();
            for &k in &tail {
                data.write_record(k, &[]).unwrap();
            }
            let prefix = data.finish();
            let mut data = Encoder::new(prefix.clone(), Limits::DEFAULT);
            data.write_record(kind::END_BOOK, &[]).unwrap();
            stage.replace_blob(&owner, data.finish()).unwrap();
            cache(&mut stage, &source).unwrap();
            let bytes = stage.blob(&owner).unwrap();
            assert!(bytes.starts_with(&prefix), "{tail:?}");
            let kinds = Records::new(&bytes[prefix.len()..], Limits::DEFAULT)
                .map(|r| r.unwrap().kind())
                .collect::<Vec<_>>();
            assert_eq!(
                kinds,
                [
                    kind::BEGIN_PIVOT_CACHE_IDS,
                    kind::BEGIN_PIVOT_CACHE_ID,
                    kind::END_PIVOT_CACHE_ID,
                    kind::END_PIVOT_CACHE_IDS,
                    kind::END_BOOK
                ]
            );
        }
    }
}
