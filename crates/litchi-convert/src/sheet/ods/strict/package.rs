//! Match the physical package, its relationship graph and all referenced
//! XML. In particular, extra parts and their relationship members cannot
//! be hidden by only following the first office-document relationship.
use super::{
    Category, Check, Element, Item, SHEET, SHEET_NS, STYLES, WORKBOOK, styles, workbook, worksheet,
    xml,
};
use litchi_opc::{
    PackURI,
    constants::{content_type as ct, relationship_type as rt},
    phys_pkg::PhysPkgReader,
};
use soapberry_zip::extra_fields::{ExtraFieldId, ExtraFields};
use std::collections::BTreeSet;

const CORE: &str = "/docProps/core.xml";
const APP: &str = "/docProps/app.xml";
const STRINGS: &str = "/xl/sharedStrings.xml";
const TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn part_type(part: &str) -> Check<&'static str> {
    match part {
        WORKBOOK => Ok(ct::SML_SHEET_MAIN),
        SHEET => Ok(ct::SML_WORKSHEET),
        STYLES => Ok(ct::SML_STYLES),
        STRINGS => Ok(ct::SML_SHARED_STRINGS),
        CORE => Ok(ct::OPC_CORE_PROPERTIES),
        APP => Ok(ct::OFC_EXTENDED_PROPERTIES),
        _ => Err(Item::new(part)),
    }
}

fn read(pkg: &PhysPkgReader<'_>, path: &str) -> Check<Element> {
    let uri = PackURI::new(path).map_err(|_| Item::new(path))?;
    let raw = pkg.blob_for(&uri).map_err(|_| Item::new(path))?;
    xml::parse(&raw).map_err(|e| {
        e.in_part(
            path,
            if path == SHEET {
                Category::Cells
            } else {
                Category::Other
            },
        )
    })
}

fn content_types(pkg: &PhysPkgReader<'_>, parts: &BTreeSet<&str>) -> Check<()> {
    let bytes = pkg
        .content_types_xml()
        .map_err(|_| Item::new("missing content types"))?;
    let root = xml::parse(&bytes)?;
    root.root("Types", TYPES_NS)?;
    root.exact(&[("xmlns", TYPES_NS)])?;
    let mut seen = BTreeSet::new();
    for entry in &root.children {
        match entry.name.as_str() {
            "Default" => {
                let ext = entry.required("Extension")?;
                let ty = match ext {
                    "rels" => ct::OPC_RELATIONSHIPS,
                    "xml" => "application/xml",
                    _ => return Err(entry.field("Extension")),
                };
                if !seen.insert(ext) {
                    return Err(entry.field("Extension"));
                }
                entry.leaf(&[("Extension", ext), ("ContentType", ty)])?;
            },
            "Override" => {
                let path = entry.required("PartName")?;
                if !parts.contains(path) || !seen.insert(path) {
                    return Err(Item::new(format!("Override/@PartName={path}")));
                }
                entry.leaf(&[("PartName", path), ("ContentType", part_type(path)?)])?;
            },
            _ => return Err(Item::new(&entry.name)),
        }
    }
    for required in parts.iter().copied().chain(["rels"]) {
        if !seen.contains(required) {
            return Err(Item::new(format!("missing content type for {required}")));
        }
    }
    Ok(())
}

fn relationships(pkg: &PhysPkgReader<'_>, owner: &str, parts: &BTreeSet<&str>) -> Check<String> {
    let uri = PackURI::new(owner).map_err(|_| Item::new(owner))?;
    let bytes = pkg
        .rels_xml_for(&uri)
        .map_err(|_| Item::new(owner))?
        .ok_or_else(|| Item::new("missing relationships"))?;
    let root = xml::parse(&bytes)?;
    root.root("Relationships", REL_NS)?;
    root.exact(&[("xmlns", REL_NS)])?;
    let mut targets = BTreeSet::new();
    let mut ids = BTreeSet::new();
    let mut sheet_id = String::new();
    for rel in &root.children {
        if rel.name != "Relationship" {
            return Err(Item::new(&rel.name));
        }
        let target = rel.required("Target")?;
        let id = rel.required("Id")?;
        if id.is_empty() || !id.bytes().all(|b| b.is_ascii_alphanumeric()) || !ids.insert(id) {
            return Err(rel.field("Id"));
        }
        let (path, kind) = match (owner, target) {
            ("/", "xl/workbook.xml" | WORKBOOK) => (WORKBOOK, rt::OFFICE_DOCUMENT),
            ("/", "docProps/core.xml" | CORE) => (CORE, rt::CORE_PROPERTIES),
            ("/", "docProps/app.xml" | APP) => (APP, rt::EXTENDED_PROPERTIES),
            (WORKBOOK, "worksheets/sheet1.xml" | SHEET) => {
                sheet_id = id.to_owned();
                (SHEET, rt::WORKSHEET)
            },
            (WORKBOOK, "styles.xml" | STYLES) => (STYLES, rt::STYLES),
            (WORKBOOK, "sharedStrings.xml" | STRINGS) => (STRINGS, rt::SHARED_STRINGS),
            _ => return Err(Item::new(format!("Relationship/@Target={target}"))),
        };
        if !parts.contains(path) || !targets.insert(path) {
            return Err(Item::new(format!("Relationship/@Target={target}")));
        }
        rel.leaf(&[("Id", id), ("Target", target), ("Type", kind)])?;
    }
    let expected = if owner == "/" {
        [WORKBOOK, CORE, APP]
    } else {
        [SHEET, STYLES, STRINGS]
    };
    for path in expected {
        if parts.contains(path) && !targets.contains(path) {
            return Err(Item::new(format!("missing relationship for {path}")));
        }
    }
    Ok(sheet_id)
}

fn metadata(root: &Element, path: &str) -> Check<()> {
    // These metadata roots have no fields. Locale and application-specific
    // properties are deliberately outside the admitted vocabulary.
    let (tag, ns) = match path {
        CORE => (
            "cp:coreProperties",
            "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        ),
        APP => (
            "Properties",
            "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
        ),
        _ => return Err(Item::new(path)),
    };
    if root.name != tag {
        return Err(Item::new(&root.name));
    }
    let key = if path == CORE { "xmlns:cp" } else { "xmlns" };
    if root.required(key)? != ns {
        return Err(root.field(key));
    }
    let optional = if path == CORE {
        &[
            ("xmlns:dc", "http://purl.org/dc/elements/1.1/"),
            ("xmlns:dcterms", "http://purl.org/dc/terms/"),
            ("xmlns:dcmitype", "http://purl.org/dc/dcmitype/"),
            ("xmlns:xsi", "http://www.w3.org/2001/XMLSchema-instance"),
        ][..]
    } else {
        &[(
            "xmlns:vt",
            "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
        )][..]
    };
    let mut fields = vec![(key, ns)];
    fields.extend(
        optional
            .iter()
            .copied()
            .filter(|(k, _)| root.attr(k).is_some()),
    );
    root.leaf(&fields)
}

// A ZIP consumer can prefer an alternate name from either header. Admit
// only the Info-ZIP path format with a verified, identical name and the
// simple modification-time field. Unknown extensions may affect naming.
fn check_extra_fields(name: &str, central: ExtraFields<'_>, local: ExtraFields<'_>) -> Check<()> {
    let mut unknown = None;
    for (header, mut fields) in [("central", central), ("local", local)] {
        let mut path = false;
        let mut timestamp = false;
        for (id, data) in fields.by_ref() {
            match id {
                ExtraFieldId::INFO_ZIP_UNICODE_PATH => {
                    // Version 1, CRC-32 of the header name, UTF-8 path. The
                    // canonical names admitted by inspect are all ASCII.
                    if path
                        || data.len() != 5 + name.len()
                        || data[0] != 1
                        || data[1..5] != soapberry_zip::crc32(name.as_bytes()).to_le_bytes()
                        || &data[5..] != name.as_bytes()
                    {
                        return Err(Item::new(format!(
                            "{name} {header} ZIP Unicode Path (0x7075)"
                        )));
                    }
                    path = true;
                },
                ExtraFieldId::EXTENDED_TIMESTAMP
                    if !timestamp && matches!(data, [1, _, _, _, _]) =>
                {
                    timestamp = true;
                },
                // Check both headers for a conflicting path before reporting
                // a less specific unsupported field.
                _ => unknown = Some((header, id)),
            }
        }
        // The iterator stops on a short field header or payload.
        if !fields.remaining_bytes().is_empty() {
            return Err(Item::new(format!(
                "{name} {header} malformed ZIP extra fields"
            )));
        }
    }
    if let Some((header, id)) = unknown {
        return Err(Item::new(format!(
            "{name} {header} ZIP extra field 0x{:04x}",
            id.as_u16()
        )));
    }
    Ok(())
}

pub(super) fn inspect(pkg: &PhysPkgReader<'_>, input: &[u8]) -> Check<()> {
    // Only canonical ASCII names are admitted. Match OPC identities
    // case-insensitively, then require their exact physical spelling. This
    // also excludes percent escapes, dot segments and separator aliases.
    const MEMBERS: [&str; 9] = [
        "/[Content_Types].xml",
        "/_rels/.rels",
        "/xl/_rels/workbook.xml.rels",
        WORKBOOK,
        SHEET,
        STYLES,
        STRINGS,
        CORE,
        APP,
    ];
    // PhysPkgReader has already enforced the ZIP budgets. Its lookup
    // names are normalized, so compare the original central and local
    // names before using any of them as lookup keys.
    let archive =
        soapberry_zip::ZipArchive::from_slice(input).map_err(|_| Item::new("ZIP inventory"))?;
    let mut parts = BTreeSet::new();
    for entry in archive.entries() {
        let entry = entry.map_err(|_| Item::new("ZIP central directory"))?;
        let raw = entry.file_path().as_bytes();
        let name = std::str::from_utf8(raw).map_err(|_| Item::new("ZIP name encoding"))?;
        let Some(&path) = MEMBERS.iter().find(|p| p[1..].eq_ignore_ascii_case(name)) else {
            return Err(Item::new(name));
        };
        let local = archive
            .get_entry(entry.wayfinder())
            .map_err(|_| Item::new(name))?;
        if &path[1..] != name || local.file_path().as_bytes() != raw || !parts.insert(path) {
            return Err(Item::new(format!("alias or duplicate {name}")));
        }
        check_extra_fields(name, entry.extra_fields(), local.extra_fields())?;
    }
    if parts.len() != pkg.len() {
        return Err(Item::new("inconsistent ZIP inventory"));
    }
    for required in &MEMBERS[..6] {
        if !parts.contains(required) {
            return Err(Item::new(format!("missing {required}")));
        }
    }
    for member in &MEMBERS[..3] {
        parts.remove(member);
    }
    content_types(pkg, &parts).map_err(|e| e.in_part("[Content_Types].xml", Category::Other))?;
    relationships(pkg, "/", &parts).map_err(|e| e.in_part("_rels/.rels", Category::Other))?;
    let id = relationships(pkg, WORKBOOK, &parts)
        .map_err(|e| e.in_part("xl/_rels/workbook.xml.rels", Category::Other))?;
    workbook(&read(pkg, WORKBOOK)?, &id).map_err(|e| e.in_part(WORKBOOK, Category::Other))?;
    let style = worksheet(&read(pkg, SHEET)?).map_err(|e| e.in_part(SHEET, Category::Cells))?;
    styles::inspect(&read(pkg, STYLES)?, style)
        .map_err(|e| e.in_part(STYLES, Category::CellStyles))?;
    if parts.contains(STRINGS) {
        let sst = read(pkg, STRINGS)?;
        sst.root("sst", SHEET_NS)
            .and_then(|()| sst.leaf(&[("xmlns", SHEET_NS), ("count", "0"), ("uniqueCount", "0")]))
            .map_err(|e| e.in_part(STRINGS, Category::Cells))?;
    }
    for path in [CORE, APP] {
        if parts.contains(path) {
            metadata(&read(pkg, path)?, path).map_err(|e| e.in_part(path, Category::Metadata))?;
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{ExtraFields, check_extra_fields};

    #[test]
    fn malformed_extra_fields_cannot_end_an_inventory_early() {
        let timestamp = [0x55, 0x54, 5, 0, 1, 0, 0, 0, 0];
        let check = |bytes: &[u8]| {
            check_extra_fields(
                "xl/styles.xml",
                ExtraFields::new(&[]),
                ExtraFields::new(bytes),
            )
        };
        assert!(check(&timestamp).is_ok());
        assert!(check(&timestamp.repeat(2)).is_err());
        for suffix in [&[0x75][..], &[0x75, 0x70, 1], &[0x75, 0x70, 4, 0, 1]] {
            assert!(check(&[timestamp.as_slice(), suffix].concat()).is_err());
        }
    }
}
