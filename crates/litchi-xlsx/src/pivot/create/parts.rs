//! Publish a new report and reuse a cache only if its saved rows still match.

use super::{Source, bad, unsupported};
use crate::part_edit::Staged;
use crate::pivot::{write_pivot_cache_definition, write_pivot_cache_records};
use crate::raw::catalog_edit;
use crate::source_limits::validate_xml_limits;
use crate::{Result, Workbook};
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI};

pub(super) fn name(pkg: &OpcPackage, requested: Option<&str>) -> Result<String> {
    let mut names = std::collections::HashSet::new();
    for part in pkg
        .iter_parts()
        .filter(|p| p.content_type() == ct::SML_PIVOT_TABLE)
    {
        let xml = pkg.get_part(part.partname())?.blob();
        validate_xml_limits(xml, pkg.read_limits())?;
        names.insert(crate::sheet::key(
            &crate::workbook::worksheet::parse_pivot(xml)?.name,
        ));
    }
    if let Some(name) = requested {
        if name.trim().is_empty()
            || name.encode_utf16().count() > 255
            || name.chars().any(char::is_control)
            || names.contains(&crate::sheet::key(name))
        {
            return Err(bad(
                "name",
                "expected a unique pivot name of at most 255 characters",
            ));
        }
        return Ok(name.to_owned());
    }
    for i in 1..=names.len() + 1 {
        let name = format!("PivotTable{i}");
        if !names.contains(&crate::sheet::key(&name)) {
            return Ok(name);
        }
    }
    Err(bad("name", "no available pivot name"))
}

fn part(stage: &mut Staged, prefix: &str, ty: &str, xml: String) -> Result<PackURI> {
    validate_xml_limits(xml.as_bytes(), stage.opc().read_limits())?;
    let uri = stage.free_name(prefix, ".xml")?;
    stage.opc_mut()?.add_part(Box::new(BlobPart::new(
        uri.clone(),
        ty.to_owned(),
        xml.into_bytes(),
    )));
    stage.touch(&uri);
    Ok(uri)
}

pub(in crate::pivot) fn link(
    stage: &mut Staged,
    from: &PackURI,
    to: &PackURI,
    ty: &str,
) -> Result<String> {
    let id = stage
        .opc_mut()?
        .get_part_mut(from)?
        .relate_to(&to.relative_ref(from.base_uri()), ty);
    stage.touch(from);
    Ok(id)
}

pub(in crate::pivot) fn cache(
    stage: &mut Staged,
    book: &Workbook,
    source: Source,
) -> Result<(u32, PackURI)> {
    let workbook = stage.opc().main_document_part()?;
    if catalog_edit::dialect(workbook.blob())? != catalog_edit::Dialect::Transitional {
        return Err(unsupported(
            "source",
            "pivot creation requires a transitional workbook",
        ));
    }
    let definition = write_pivot_cache_definition(&source.cache)?;
    let records = write_pivot_cache_records(&source.records)?;
    let mut id = 0;
    for cache in book.pivot_caches() {
        id = id.max(cache.cache_id);
        if let Some(rel) = workbook.rels().get(&cache.relationship_id)
            && !rel.is_external()
            && rel.reltype() == rt::PIVOT_CACHE_DEFINITION
        {
            let uri = rel.target_partname()?;
            let existing = stage.opc().get_part(&uri)?;
            if existing.content_type() == ct::SML_PIVOT_CACHE_DEFINITION
                && existing.blob() == definition.as_bytes()
                && let Some(saved) = existing.rels().get("rId1")
                && !saved.is_external()
                && saved.reltype() == rt::PIVOT_CACHE_RECORDS
                && stage.blob(&saved.target_partname()?)? == records.as_bytes()
            {
                return Ok((cache.cache_id, uri));
            }
        }
    }
    let id = id
        .checked_add(1)
        .ok_or_else(|| bad("source", "no available cache id"))?;
    let owner = workbook.partname().clone();
    let uri = part(
        stage,
        "/xl/pivotCache/pivotCacheDefinition",
        ct::SML_PIVOT_CACHE_DEFINITION,
        definition,
    )?;
    let rows = part(
        stage,
        "/xl/pivotCache/pivotCacheRecords",
        ct::SML_PIVOT_CACHE_RECORDS,
        records,
    )?;
    link(stage, &uri, &rows, rt::PIVOT_CACHE_RECORDS)?;
    let rid = link(stage, &owner, &uri, rt::PIVOT_CACHE_DEFINITION)?;
    let xml = stage.blob(&owner)?;
    let (at, present) = crate::workbook::settings::pivot_cache_slot(xml, book.len())?;
    let ns = catalog_edit::Dialect::Transitional.worksheet_namespace();
    let entry = format!(
        r#"<pivotCache xmlns="{ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" cacheId="{id}" r:id="{rid}"/>"#
    );
    let mut edit = (
        at..at,
        format!(r#"<pivotCaches xmlns="{ns}">{entry}</pivotCaches>"#),
    );
    if present {
        let mut reader = quick_xml::Reader::from_reader(&xml[at..]);
        match reader.read_event().map_err(crate::error::malformed)? {
            quick_xml::events::Event::Start(tag) => {
                let end = reader
                    .read_to_end(tag.name())
                    .map_err(crate::error::malformed)?;
                let offset = at + end.end as usize;
                edit = (offset..offset, entry);
            },
            quick_xml::events::Event::Empty(tag) => {
                let end = at + reader.buffer_position() as usize;
                let name = String::from_utf8_lossy(tag.name().as_ref()).into_owned();
                edit = (end - 2..end, format!(">{entry}</{name}>"));
            },
            _ => {
                return Err(unsupported(
                    "source",
                    "cannot locate the pivot cache collection",
                ));
            },
        }
    }
    let xml = crate::workbook::settings::splice(xml, vec![edit])?;
    stage.replace_blob(&owner, xml)?;
    Ok((id, uri))
}

pub(super) fn table(
    stage: &mut Staged,
    sheet: &PackURI,
    cache: &PackURI,
    xml: String,
) -> Result<usize> {
    let uri = part(
        stage,
        "/xl/pivotTables/pivotTable",
        ct::SML_PIVOT_TABLE,
        xml,
    )?;
    link(stage, &uri, cache, rt::PIVOT_CACHE_DEFINITION)?;
    let id = link(stage, sheet, &uri, rt::PIVOT_TABLE)?;
    Ok(stage
        .opc()
        .get_part(sheet)?
        .rels()
        .iter()
        .filter(|rel| {
            matches!(rel.reltype(), rt::PIVOT_TABLE | rt::STRICT_PIVOT_TABLE)
                && rel.r_id() < id.as_str()
        })
        .count())
}
