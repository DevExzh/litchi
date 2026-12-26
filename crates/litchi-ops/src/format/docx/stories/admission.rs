//! Closed batch grammar. Capture checks the exact properties it emits.
//! Replay stages the same validated parts in a private OPC edit.
use super::{
    Arc, BlobPart, Code, Engine, Error, LIMIT, MAX_PARTS, ObjectContent, OpcPackage, PARTS,
    PackURI, Props, Result, STANDARD, TargetMode, block_root, image_type, part, relate, root, rt,
};
use std::collections::HashSet;

pub(super) struct Admitted<'a> {
    pub blocks: Vec<Option<(&'a str, &'a str)>>,
    pub section: Option<&'a str>,
}

#[cold]
#[inline(never)]
pub(super) fn error(key: &str, reason: &'static str) -> Error {
    Error::new(Code::InvalidValue, reason).with_property_wire(key)
}

fn ncname(name: &str) -> bool {
    litchi_ooxml_common::xml_name::is_ncname(name)
}

pub(super) fn check<'a>(
    props: &'a Props<'_>,
    mut opc: Option<&mut OpcPackage>,
    document: &PackURI,
) -> Result<Admitted<'a>> {
    let mut seen = HashSet::new();
    let mut bytes = 0;
    let mut parts = 0;
    for (key, value) in props.iter() {
        let key = key.as_str();
        let value = value
            .as_text()
            .ok_or_else(|| error(key, "expected a text value"))?;
        if !seen.insert(key) {
            return Err(error(key, "duplicate story key"));
        }
        bytes += key.len() + value.len();
        if bytes > LIMIT {
            return Err(error(key, "DOCX stories exceed 4194304 bytes"));
        }
        if !matches!(
            key.split('/').next(),
            Some("block" | "section" | "link" | "image" | "ole" | "package")
        ) {
            parts += 1;
            if parts > MAX_PARTS {
                return Err(error(key, "DOCX stories exceed 128 parts"));
            }
        }
    }
    let mut names = Vec::new();
    let mut section = None;
    let mut blocks = Vec::new();
    for (key, value) in props.iter() {
        let key = key.as_str();
        let (kind, id) = key.split_once('/').unwrap_or((key, ""));
        let value = value.as_text().unwrap_or_default();
        match kind {
            "block" | "section" => {
                let tag = root(value).map_err(|_| error(key, "invalid block XML"))?;
                if !value.starts_with('<') || value.starts_with("<?") {
                    return Err(error(key, "expected a single XML block"));
                }
                if key == "section" && tag == "sectPr" {
                    section = Some(value);
                } else if kind == "block" && block_root(&tag) {
                    let index = id
                        .parse::<usize>()
                        .ok()
                        .and_then(|n| n.checked_sub(1))
                        .filter(|&i| {
                            i < props.len()
                                + crate::transaction::SemanticLimits::default().max_operations()
                        })
                        .ok_or_else(|| error(key, "invalid block position"))?;
                    if index >= blocks.len() {
                        blocks.resize(index + 1, None);
                    }
                    if blocks[index].replace((key, value)).is_some() {
                        return Err(error(key, "duplicate block position"));
                    }
                } else {
                    return Err(error(key, "wrong block XML root"));
                }
            },
            "media" | "embeddings" => {
                let bad = || error(key, "invalid DOCX payload");
                let (n, ext) = id.split_once('.').ok_or_else(bad)?;
                n.parse::<u32>().map_err(|_| bad())?;
                let (ct, data) = if kind == "media" {
                    (image_type(ext).ok_or_else(bad)?, value)
                } else {
                    value
                        .strip_prefix("data:")
                        .and_then(|s| s.split_once(";base64,"))
                        .filter(|(ct, _)| {
                            ObjectContent::accepts_content_type(ct)
                                && ObjectContent::accepts_extension(ext)
                        })
                        .ok_or_else(bad)?
                };
                let data = STANDARD.decode(data).map_err(|_| bad())?;
                if ext == "svg"
                    && (!litchi_docx::document::NewPicture::is_svg(&data)
                        || litchi_opc::validate_source_xml_bytes(
                            &part(key)?,
                            &data,
                            Default::default(),
                        )
                        .is_err())
                {
                    return Err(error(key, "invalid SVG payload"));
                }
                if let Some(opc) = opc.as_deref_mut() {
                    opc.try_add_part(Box::new(BlobPart::new(part(key)?, ct.to_owned(), data)))
                        .map_err(|_| error(key, "duplicate payload part"))?;
                }
            },
            "image" | "ole" | "package" | "link" => {
                if !id
                    .split_once('/')
                    .is_some_and(|(owner, id)| ncname(owner) && ncname(id))
                {
                    return Err(error(key, "invalid relationship key"));
                }
            },
            _ => {
                let &(_, expected, ct, rt) = PARTS
                    .iter()
                    .find(|p| p.0 == kind)
                    .ok_or_else(|| error(key, "unknown DOCX story key"))?;
                if !ncname(id) || id == "body" || names.iter().any(|(other, _)| *other == id) {
                    return Err(error(key, "invalid or duplicate story relationship"));
                }
                if !root(value).is_ok_and(|name| name == expected) {
                    return Err(error(key, "invalid story XML or root"));
                }
                let target = if kind == expected {
                    format!("{kind}.xml")
                } else {
                    format!("{kind}{}.xml", names.len() + 1)
                };
                let name = part(&target)?;
                if let Some(opc) = opc.as_deref_mut() {
                    opc.try_add_owned_xml_part_bytes(
                        name.clone(),
                        ct.to_owned(),
                        Arc::new(value.as_bytes().to_vec()),
                    )
                    .map_err(|_| error(key, "duplicate story part"))?;
                    relate(opc, document, rt, &target, id)
                        .map_err(|_| error(key, "conflicting story relationship"))?;
                }
                names.push((id, name));
            },
        }
    }
    for (key, value) in props.iter() {
        let key = key.as_str();
        let Some((kind, edge)) = key.split_once('/') else {
            continue;
        };
        let (relationship, prefix) = match kind {
            "link" => (rt::HYPERLINK, ""),
            "image" => (rt::IMAGE, "media/"),
            "ole" => (rt::OLE_OBJECT, "embeddings/"),
            "package" => (rt::PACKAGE, "embeddings/"),
            _ => continue,
        };
        let (owner, id) = edge
            .split_once('/')
            .ok_or_else(|| error(key, "invalid relationship key"))?;
        let owner = if owner == "body" {
            document
        } else {
            &names
                .iter()
                .find(|(name, _)| *name == owner)
                .ok_or_else(|| error(key, "unknown relationship owner"))?
                .1
        };
        let target = value.as_text().unwrap_or_default();
        let mode = if relationship == rt::HYPERLINK {
            if target.is_empty() {
                return Err(error(key, "empty hyperlink"));
            }
            TargetMode::External
        } else {
            if !target.starts_with(prefix) || !seen.contains(target) {
                return Err(error(key, "missing or incompatible payload reference"));
            }
            TargetMode::Internal
        };
        if let Some(opc) = opc.as_deref_mut() {
            opc.get_part_mut(owner)?
                .rels_mut()
                .try_add_relationship(
                    relationship.to_owned(),
                    target.to_owned(),
                    id.to_owned(),
                    mode,
                )
                .map_err(|_| error(key, "conflicting relationship"))?;
        }
    }
    Ok(Admitted { blocks, section })
}
