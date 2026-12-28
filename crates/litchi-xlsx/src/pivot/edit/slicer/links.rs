//! Workbook and worksheet extension entries. Only the referenced child changes.
use super::{Element, PackURI, Result, Staged, invalid};
use crate::part_edit::remove_unreferenced;
use crate::slicer_cache::package::edit_extension;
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

pub(super) fn cache_id(stage: &mut Staged, uri: &PackURI, root: &Element) -> Result<u32> {
    let present = root
        .list("extLst")
        .iter()
        .find(|e| e.attr("uri").is_some_and(|v| v.eq_ignore_ascii_case(CACHE)))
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
    let bytes = stage.blob(uri)?;
    if let Some(e) = present {
        let tag = crate::sheet::settings::attrs(
            &bytes[e.span.clone()],
            &[("pivotCacheId", Some(id.to_string()))],
        )?;
        let mut out = bytes.to_vec();
        out.splice(e.span.clone(), tag);
        stage.replace_blob(uri, out)?;
        return Ok(id);
    }
    let entry = format!(
        r#"<ext xmlns="{SML}" uri="{CACHE}" xmlns:x14="{X14}"><x14:pivotCacheDefinition pivotCacheId="{id}"/></ext>"#
    );
    let updated = edit_extension(
        bytes,
        SML,
        CACHE,
        &stage.opc().read_limits(),
        &mut |_| Ok(()),
        &mut |_| Ok(entry.as_bytes().to_vec()),
    )?;
    stage.replace_blob(uri, updated)?;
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
    let updated = edit_extension(
        xml,
        SML,
        guid,
        &stage.opc().read_limits(),
        &mut |_| Ok(()),
        &mut |present| {
            let tag = format!(r#"<x14:{item} xmlns:x14="{X14}" xmlns:r="{REL}" r:id="{id}"/>"#);
            let Some(bytes) = present else {
                if !add {
                    return Err(invalid("missing slicer extension"));
                }
                return Ok(format!(r#"<ext xmlns="{SML}" uri="{guid}" xmlns:x14="{X14}"><x14:{list}>{tag}</x14:{list}></ext>"#).into_bytes());
            };
            let ext = Element::parse(bytes)?;
            let group = ext
                .child(list)
                .ok_or_else(|| invalid("missing slicer list"))?;
            if add {
                return append(bytes, group, &tag);
            }
            let entry = group
                .children
                .iter()
                .find(|v| {
                    &*v.name == item && v.attrs.iter().any(|(k, v)| k.ends_with(":id") && **v == id)
                })
                .ok_or_else(|| invalid("missing slicer reference"))?;
            if group.children.len() == 1 && ext.children.len() == 1 {
                return Ok(Vec::new());
            }
            let span = if group.children.len() == 1 {
                &group.span
            } else {
                &entry.span
            };
            splice(bytes, vec![(span.clone(), String::new())])
        },
    )?;
    stage.replace_blob(parent, updated)?;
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
    let root = Element::parse(xml)?;
    let changes: Vec<_> = versions
        .iter()
        .filter(|(k, v)| root.number(k).unwrap_or(0) < *v)
        .map(|(k, v)| (*k, Some(v.to_string())))
        .collect();
    let mut out = if guid.is_empty()
        || root
            .list("extLst")
            .iter()
            .any(|e| e.attr("uri").is_some_and(|v| v.eq_ignore_ascii_case(guid)))
    {
        if changes.is_empty() {
            return Ok(());
        }
        xml.to_vec()
    } else {
        let entry = format!(r#"<ext xmlns="{SML}" uri="{guid}" xmlns:x14="{X14}">{payload}</ext>"#);
        edit_extension(
            xml,
            SML,
            guid,
            &stage.opc().read_limits(),
            &mut |_| Ok(()),
            &mut |_| Ok(entry.as_bytes().to_vec()),
        )?
    };
    if !changes.is_empty() {
        let content = crate::sheet::settings::attrs(&out[root.span.start..], &changes)?;
        out.truncate(root.span.start);
        out.extend(content);
    }
    stage.replace_blob(uri, out)?;
    Ok(())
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
