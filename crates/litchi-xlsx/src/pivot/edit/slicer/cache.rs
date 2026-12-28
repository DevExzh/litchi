//! Connect a view to a worksheet pivot field, sharing an existing cache when possible.
use super::{Element, PackURI, Result, Staged, bad, links, parts, unsupported};
use crate::sheet::equivalent;
use crate::slicer::{CACHE_CONTENT_TYPE, CACHE_RELATIONSHIP_TYPE};
use crate::workbook::worksheet::related_names;
use quick_xml::escape::escape;
use std::fmt::Write as _;

struct Cache {
    uri: PackURI,
    name: String,
    binding: crate::slicer::Binding,
    uid: bool,
}

#[inline(never)]
fn caches(
    stage: &Staged,
    target: Option<(u32, &str)>,
    tables_only: bool,
    visit: &mut dyn FnMut(Cache) -> bool,
) -> Result<()> {
    for uri in related_names(
        stage.opc().main_document_part()?.rels(),
        &[CACHE_RELATIONSHIP_TYPE],
    )? {
        let xml = stage.blob(&uri)?;
        if tables_only && memchr::memmem::find(xml, b"tableSlicerCache").is_none() {
            continue;
        }
        let (name, binding) = crate::slicer::binding(xml, target)?;
        let uid = target.is_some() && memchr::memmem::find(xml, b":uid=").is_some();
        if !visit(Cache {
            uri,
            name,
            binding,
            uid,
        }) {
            break;
        }
    }
    Ok(())
}

pub(super) fn tables(stage: &Staged) -> Result<std::collections::HashSet<Box<str>>> {
    let mut tables = std::collections::HashSet::new();
    caches(stage, None, true, &mut |c| {
        if c.binding.table {
            tables.insert(crate::sheet::key(&c.name));
        }
        true
    })?;
    Ok(tables)
}

pub(super) fn connect(
    stage: &mut Staged,
    book: &crate::Workbook,
    sheet: usize,
    pivot: usize,
    field: &str,
) -> Result<(String, String)> {
    let table = super::super::Existing::read(stage, book, sheet, pivot)?;
    let tab = super::super::remove::tab(stage, sheet)?;
    let part = stage.opc().get_part(&table.uri)?;
    let uri = crate::pivot::reader::reports::cache_name(part.rels())
        .ok_or_else(|| unsupported("pivotTable", "the pivot needs a worksheet cache"))?;
    let xml = stage.blob(&uri)?;
    crate::source_limits::validate_xml_limits(xml, stage.opc().read_limits())?;
    let root = Element::parse(xml)?;
    if root.child("cacheSource").and_then(|e| e.attr("type")) != Some("worksheet") {
        return Err(unsupported(
            "pivotTable",
            "only worksheet pivot caches support these slicers",
        ));
    }
    let (index, column) = root
        .list("cacheFields")
        .iter()
        .enumerate()
        .find(|(_, e)| e.attr("name").is_some_and(|s| equivalent(s, field)))
        .ok_or_else(|| bad("field", "no such pivot cache field"))?;
    let field = column.attr("name").unwrap_or(field);
    let items = column.list("sharedItems");
    if items.is_empty() || column.child("fieldGroup").is_some() || items.len() > 250_000 {
        return Err(unsupported(
            "field",
            "a slicer needs an ungrouped field with shared items",
        ));
    }
    let mut taken = std::collections::HashSet::new();
    let mut uid = false;
    let mut existing = None;
    caches(stage, Some((tab, &table.name)), false, &mut |c| {
        if c.binding.connected && equivalent(&c.binding.field, field) {
            existing = Some(c.name);
            return false;
        }
        uid |= c.uid;
        taken.insert(crate::sheet::key(&c.name));
        true
    })?;
    if let Some(name) = existing {
        return Ok((name, field.to_owned()));
    }
    for name in book.defined_names() {
        taken.insert(crate::sheet::key(&name.name));
    }
    let stem = format!(
        "Slicer_{}",
        field
            .chars()
            .take(220)
            .map(|c| if c.is_alphanumeric() { c } else { '_' })
            .collect::<String>()
    );
    let mut name = stem.clone();
    let mut n = 1;
    while taken.contains(&crate::sheet::key(&name)) {
        n += 1;
        name = format!("{stem}_{n}");
    }
    let id = links::cache_id(stage, &uri, &root)?;
    let uid = if uid {
        format!(
            r#" xmlns:xr10="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10" xr10:uid="{{00000000-{n:04X}-4000-8000-{id:08X}{index:04X}}}""#
        )
    } else {
        String::new()
    };
    let mut data = format!(
        r#"<slicerCacheDefinition xmlns="{}" name="{name}" sourceName="{}"{uid}><pivotTables><pivotTable tabId="{tab}" name="{}"/></pivotTables><data><tabular pivotCacheId="{id}"><items count="{}">"#,
        links::X14,
        escape(field),
        escape(&table.name),
        items.len()
    );
    // A single page selection indexes the displayed item list. Its x
    // attribute indexes sharedItems, whose order is independent.
    let definition = &table.definition;
    let field_items = definition
        .list("pivotFields")
        .get(index)
        .ok_or_else(|| unsupported("field", "missing pivot field"))?
        .list("items");
    let page = definition
        .list("pageFields")
        .iter()
        .find(|p| p.number("fld") == Some(index as u32))
        .and_then(|p| p.number("item"));
    let mut selected = vec![page.is_none(); items.len()];
    if let Some(i) = page {
        let x = field_items
            .get(i as usize)
            .and_then(|e| e.number("x"))
            .and_then(|x| selected.get_mut(x as usize))
            .ok_or_else(|| unsupported("field", "invalid pivot page selection"))?;
        *x = true;
    } else {
        for item in field_items {
            if let Some(x) = item.number("x").and_then(|x| selected.get_mut(x as usize)) {
                *x = !item.flag("h", false);
            }
        }
    }
    let mut order: Vec<_> = field_items.iter().filter_map(|i| i.number("x")).collect();
    if order.is_empty() {
        let members = super::super::read::members(column)?;
        order = litchi_sheet::pivot::Source::member_order(&members, crate::sheet::key);
    }
    let mut seen = vec![false; items.len()];
    if order.len() != items.len()
        || order.iter().any(|&x| {
            seen.get_mut(x as usize)
                .is_none_or(|b| std::mem::replace(b, true))
        })
    {
        return Err(unsupported(
            "field",
            "pivot items do not match the shared items",
        ));
    }
    for x in order {
        let on = selected[x as usize];
        let _ = write!(data, r#"<i x="{x}" s="{}"/>"#, u8::from(on));
    }
    data.push_str("</items></tabular></data></slicerCacheDefinition>");
    let part = parts::part(
        stage,
        "/xl/slicerCaches/slicerCache",
        CACHE_CONTENT_TYPE,
        data,
    )?;
    let owner = stage.opc().main_document_part()?.partname().clone();
    links::link(stage, &owner, &part, true, true)?;
    links::defined_name(stage, &owner, &name, true)?;
    links::activate(stage, &table.uri, &uri, &owner)?;
    Ok((name, field.to_owned()))
}

pub(super) fn release(stage: &mut Staged, name: &str) -> Result<()> {
    if super::in_use(stage, None, Some(name))? {
        return Ok(());
    }
    let mut unused = None;
    caches(stage, None, false, &mut |c| {
        if equivalent(&c.name, name) && c.binding.pivot_cache_id.is_some() {
            unused = Some(c.uri);
            return false;
        }
        true
    })?;
    if let Some(uri) = unused {
        let owner = stage.opc().main_document_part()?.partname().clone();
        links::link(stage, &owner, &uri, true, false)?;
        links::defined_name(stage, &owner, name, false)?;
    }
    Ok(())
}
