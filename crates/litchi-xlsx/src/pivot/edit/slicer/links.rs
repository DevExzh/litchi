//! Workbook and worksheet extension entries. Only the referenced child changes.
use super::{Element, PackURI, Result, Staged, invalid};
use crate::part_edit::remove_unreferenced;
use crate::workbook::settings::splice;

pub(super) use crate::slicer_cache::X14;
const SML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CACHE: &str = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";

pub(super) fn append(xml: &[u8], parent: &Element, content: &str) -> Result<Vec<u8>> {
    let bytes = &xml[parent.span.clone()];
    let at = memchr::memrchr(b'<', bytes).ok_or_else(|| invalid("missing end tag"))?;
    if bytes[at..].starts_with(b"</") {
        let start = parent.span.start + at;
        splice(xml, vec![(start..start, content.to_owned())])
    } else {
        let end = parent.span.end;
        let name = bytes[1..]
            .split(|b| b.is_ascii_whitespace() || *b == b'/')
            .next()
            .unwrap_or_default();
        splice(
            xml,
            vec![(
                end - 2..end,
                format!(">{content}</{}>", String::from_utf8_lossy(name)),
            )],
        )
    }
}

// Resolve prefixes against the selected element and its ancestors.
// A foreign extension may have the same local name as an Office list.
#[inline(never)]
fn matches_ns(xml: &[u8], tag: &Element, parents: &[&Element], ns: &str) -> bool {
    let name = &xml[tag.span.start + 1..];
    let end = name
        .iter()
        .position(|b| b.is_ascii_whitespace() || matches!(b, b'/' | b'>'))
        .unwrap_or(0);
    let key = name[..end]
        .iter()
        .position(|b| *b == b':')
        .map(|i| format!("xmlns:{}", String::from_utf8_lossy(&name[..i])));
    let key = key.as_deref().unwrap_or("xmlns");
    tag.attr(key)
        .or_else(|| parents.iter().find_map(|p| p.attr(key)))
        == Some(ns)
}

#[inline(never)]
fn extension<'a>(
    xml: &[u8],
    root: &'a Element,
    guid: &str,
) -> Result<(Option<&'a Element>, Option<&'a Element>)> {
    let mut lists = root
        .children
        .iter()
        .filter(|e| &*e.name == "extLst" && matches_ns(xml, e, &[root], SML));
    let Some(list) = lists.next() else {
        return Ok((None, None));
    };
    if lists.next().is_some() {
        return Err(invalid("duplicate extension list"));
    }
    let mut entries = list.children.iter().filter(|e| {
        &*e.name == "ext"
            && e.attr("uri").is_some_and(|v| v.eq_ignore_ascii_case(guid))
            && matches_ns(xml, e, &[list, root], SML)
    });
    let ext = entries.next();
    if entries.next().is_some() {
        return Err(invalid("duplicate integration extension"));
    }
    Ok((Some(list), ext))
}

#[inline(never)]
fn insert(
    xml: &[u8],
    root: &Element,
    list: Option<&Element>,
    guid: &str,
    payload: &str,
) -> Result<Vec<u8>> {
    let entry = format!(r#"<ext xmlns="{SML}" uri="{guid}" xmlns:x14="{X14}">{payload}</ext>"#);
    if let Some(list) = list {
        return append(xml, list, &entry);
    }
    append(
        xml,
        root,
        &format!(r#"<extLst xmlns="{SML}">{entry}</extLst>"#),
    )
}

#[inline(never)]
fn attributes(
    mut xml: Vec<u8>,
    element: &Element,
    changes: &[(&str, Option<String>)],
) -> Result<Vec<u8>> {
    let tag = crate::sheet::settings::attrs(&xml[element.span.clone()], changes)?;
    xml.splice(element.span.clone(), tag);
    Ok(xml)
}

/// Keep the same part limits as the library cache writer.
fn replace_extension(stage: &mut Staged, uri: &PackURI, bytes: Vec<u8>) -> Result<()> {
    if bytes.len() > crate::slicer_cache::package::MAX_REWRITE_BYTES
        || bytes.len() as u64 > stage.opc().read_limits().max_part_bytes()
    {
        return Err(invalid("rewritten Slicer Cache XML exceeds limit"));
    }
    stage.replace_blob(uri, bytes)?;
    Ok(())
}

pub(super) fn cache_id(stage: &mut Staged, uri: &PackURI, root: &Element) -> Result<u32> {
    let xml = stage.blob(uri)?;
    let (list, ext) = extension(xml, root, CACHE)?;
    let present = ext
        .map(|e| {
            e.child("pivotCacheDefinition")
                .ok_or_else(|| invalid("missing pivot cache extension"))
        })
        .transpose()?;
    if let Some(id) = present.and_then(|e| e.number("pivotCacheId")) {
        return Ok(id);
    }
    let mut id = 10_000_000;
    for part in stage.opc().iter_parts().filter(|p| {
        p.content_type() == litchi_opc::constants::content_type::SML_PIVOT_CACHE_DEFINITION
    }) {
        let bytes = stage.blob(part.partname())?;
        for at in memchr::memmem::find_iter(bytes, b"pivotCacheId") {
            if let Some(start) = memchr::memrchr(b'<', &bytes[..at]) {
                id = id.max(
                    Element::parse(&bytes[start..])?
                        .number("pivotCacheId")
                        .unwrap_or(0),
                );
            }
        }
    }
    let id = id
        .checked_add(1)
        .ok_or_else(|| invalid("no free pivotCacheId"))?;
    let updated = if let Some(e) = present {
        attributes(xml.to_vec(), e, &[("pivotCacheId", Some(id.to_string()))])?
    } else {
        insert(
            xml,
            root,
            list,
            CACHE,
            &format!(r#"<x14:pivotCacheDefinition pivotCacheId="{id}"/>"#),
        )?
    };
    replace_extension(stage, uri, updated)?;
    Ok(id)
}

pub(super) fn link(
    stage: &mut Staged,
    parent: &PackURI,
    target: &PackURI,
    book: bool,
    add: bool,
) -> Result<()> {
    let (guid, list, item, ty) = if book {
        (
            "{BBE1A952-AA13-448e-AADC-164F8A28A991}",
            "slicerCaches",
            "slicerCache",
            crate::slicer::CACHE_RELATIONSHIP_TYPE,
        )
    } else {
        (
            "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}",
            "slicerList",
            "slicer",
            crate::slicer_cache::views::SLICERS_RELATIONSHIP_TYPE,
        )
    };
    let id = if add {
        crate::pivot::create::parts::link(stage, parent, target, ty)?
    } else {
        let ids = super::super::remove::links(stage.opc().get_part(parent)?.rels(), target);
        let [id] = ids.as_slice() else {
            return Err(invalid("ambiguous slicer relationship"));
        };
        id.clone()
    };
    let xml = stage.blob(parent)?;
    let root = Element::extensions(xml)?;
    let (extensions, current) = extension(xml, &root, guid)?;
    let tag = format!(r#"<x14:{item} xmlns:x14="{X14}" xmlns:r="{REL}" r:id="{id}"/>"#);
    let updated = if let (Some(ext), Some(ext_list)) = (current, extensions) {
        let ancestors = [ext, ext_list, &root];
        let group = ext
            .children
            .iter()
            .find(|e| &*e.name == list && matches_ns(xml, e, &ancestors, X14))
            .ok_or_else(|| invalid("missing slicer list"))?;
        if add {
            append(xml, group, &tag)?
        } else {
            let entry = group
                .children
                .iter()
                .find(|v| {
                    &*v.name == item
                        && v.attrs.iter().any(|(k, v)| k.ends_with(":id") && **v == id)
                        && matches_ns(xml, v, &[group, ext, ext_list, &root], X14)
                })
                .ok_or_else(|| invalid("missing slicer reference"))?;
            let span = if group.children.len() != 1 {
                &entry.span
            } else if ext.children.len() != 1 {
                &group.span
            } else {
                &ext.span
            };
            splice(xml, vec![(span.clone(), String::new())])?
        }
    } else if add {
        insert(
            xml,
            &root,
            extensions,
            guid,
            &format!("<x14:{list}>{tag}</x14:{list}>"),
        )?
    } else {
        return Err(invalid("missing slicer extension"));
    };
    replace_extension(stage, parent, updated)?;
    if !add {
        stage
            .opc_mut()?
            .get_part_mut(parent)?
            .rels_mut()
            .remove(&id);
        remove_unreferenced(stage.opc_mut()?, target);
        stage.touch(target);
    }
    Ok(())
}

/// Excel reserves the cache name in the workbook as a global #N/A name.
pub(super) fn defined_name(
    stage: &mut Staged,
    owner: &PackURI,
    name: &str,
    add: bool,
) -> Result<()> {
    let xml = stage.blob(owner)?;
    let root = Element::parse(xml)?;
    let list = root.child("definedNames");
    let updated = if add {
        let entry = format!(r#"<definedName xmlns="{SML}" name="{name}">#N/A</definedName>"#);
        if let Some(list) = list {
            append(xml, list, &entry)?
        } else {
            let at = root
                .children
                .iter()
                .find(|e| {
                    matches!(
                        &*e.name,
                        "calcPr" | "oleSize" | "customWorkbookViews" | "pivotCaches" | "extLst"
                    )
                })
                .ok_or_else(|| invalid("missing workbook pivot caches"))?
                .span
                .start;
            splice(
                xml,
                vec![(
                    at..at,
                    format!(r#"<definedNames xmlns="{SML}">{entry}</definedNames>"#),
                )],
            )?
        }
    } else if let Some(list) = list
        && let Some(e) = list.children.iter().find(|e| {
            e.attr("name") == Some(name)
                && e.attr("localSheetId").is_none()
                && memchr::memmem::find(&xml[e.span.clone()], b">#N/A</").is_some()
        })
    {
        let span = if list.children.len() == 1 {
            &list.span
        } else {
            &e.span
        };
        splice(xml, vec![(span.clone(), String::new())])?
    } else {
        return Ok(());
    };
    stage.replace_blob(owner, updated)?;
    Ok(())
}

// Excel can silently drop a slicer when the linked report still advertises
// the older pivot format. Keep existing extension payloads and newer versions.
fn enable(
    stage: &mut Staged,
    uri: &PackURI,
    versions: &[(&str, u32)],
    guid: &str,
    payload: &str,
) -> Result<()> {
    let xml = stage.blob(uri)?;
    let root = Element::extensions(xml)?;
    let out = if guid.is_empty() {
        let changes: Vec<_> = versions
            .iter()
            .filter(|(k, v)| root.number(k).unwrap_or(0) < *v)
            .map(|(k, v)| (*k, Some(v.to_string())))
            .collect();
        if changes.is_empty() {
            return Ok(());
        }
        attributes(xml.to_vec(), &root, &changes)?
    } else {
        let (list, existing) = extension(xml, &root, guid)?;
        if existing.is_some() {
            return Ok(());
        }
        insert(xml, &root, list, guid, payload)?
    };
    if guid.is_empty() {
        stage.replace_blob(uri, out)?;
        Ok(())
    } else {
        replace_extension(stage, uri, out)
    }
}

pub(super) fn activate(
    stage: &mut Staged,
    pivot: &PackURI,
    cache: &PackURI,
    workbook: &PackURI,
) -> Result<()> {
    enable(
        stage,
        pivot,
        &[("updatedVersion", 8), ("minRefreshableVersion", 5)],
        "",
        "",
    )?;
    enable(
        stage,
        cache,
        &[("createdVersion", 8), ("refreshedVersion", 8)],
        "",
        "",
    )?;
    enable(
        stage,
        workbook,
        &[],
        "{79F54976-1DA5-4618-B147-4CDE4B953A38}",
        "<x14:workbookPr/>",
    )?;
    if let Some(styles) = stage.styles() {
        enable(
            stage,
            &styles,
            &[],
            "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}",
            r#"<x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"/>"#,
        )?;
    }
    Ok(())
}
