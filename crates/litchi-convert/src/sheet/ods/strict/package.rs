//! Match the physical package, its relationship graph and all referenced
//! XML. In particular, extra parts and their relationship members cannot
//! be hidden by only following the first office-document relationship.
use super::{
    Category, Check, Element, Item, SHEET, SHEET_NS, STYLES, WORKBOOK, styles, workbook, worksheet,
    xml,
};
use litchi_opc::{
    OpcPackage, PackURI,
    constants::{content_type as ct, relationship_type as rt},
};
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

fn read(pkg: &OpcPackage, path: &str) -> Check<Element> {
    let uri = PackURI::new(path).map_err(|_| Item::new(path))?;
    let raw = pkg.get_part(&uri).map_err(|_| Item::new(path))?;
    xml::parse(raw.blob()).map_err(|e| {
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

fn content_types(pkg: &OpcPackage, parts: &BTreeSet<&str>) -> Check<()> {
    let bytes = pkg
        .content_types_source_bytes()
        .ok_or_else(|| Item::new("missing content types"))?;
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
    Ok(())
}

fn relationships(pkg: &OpcPackage, owner: &str, parts: &BTreeSet<&str>) -> Check<String> {
    let uri = PackURI::new(owner).map_err(|_| Item::new(owner))?;
    let (bytes, true) = pkg
        .retained_relationships_xml(&uri)
        .map_err(|_| Item::new(owner))?
        .ok_or_else(|| Item::new("missing relationships"))?
    else {
        return Err(Item::new(owner));
    };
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

pub(super) fn inspect(pkg: &OpcPackage) -> Check<()> {
    if let Some(member) = pkg.non_part_members().first() {
        return Err(Item::new(member.name()));
    }
    let parts = pkg
        .iter_parts()
        .map(|p| p.partname().as_str())
        .collect::<BTreeSet<_>>();
    for required in [WORKBOOK, SHEET, STYLES] {
        if !parts.contains(required) {
            return Err(Item::new(format!("missing {required}")));
        }
    }
    for &path in &parts {
        let ty = part_type(path)?;
        let uri = PackURI::new(path).map_err(|_| Item::new(path))?;
        if pkg
            .part_metadata(&uri)
            .is_none_or(|p| p.content_type() != ty)
        {
            return Err(Item::new(format!("{path} content type")));
        }
        if path != WORKBOOK && pkg.has_retained_relationship_member(&uri) {
            return Err(Item::new(format!("{path} relationships")));
        }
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
