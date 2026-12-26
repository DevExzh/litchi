//! Closed batch grammar. Capture checks the exact properties it emits.
//! Replay stages the same validated parts in a private OPC edit.
use super::{
    Arc, BlobPart, Code, Engine, Error, LIMIT, MAX_PARTS, OpcPackage, PARTS, PackURI, Props,
    Result, STANDARD, TargetMode, block_root, image_type, part, relate, root, rt,
};
use std::collections::HashSet;
mod references;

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
    name.len() <= 256 && litchi_ooxml_common::xml_name::is_ncname(name)
}

pub(super) fn check<'a>(
    props: &'a Props<'_>,
    mut opc: Option<&mut OpcPackage>,
    document: &PackURI,
) -> Result<Admitted<'a>> {
    let mut seen = HashSet::new();
    let mut label = None;
    let mut used_label = false;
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
        if key == "text" {
            if value.trim().is_empty() || value.chars().any(char::is_control) {
                return Err(error(key, "invalid watermark text"));
            }
            label = Some(format!(r#" string="{}""#, quick_xml::escape::escape(value)));
            continue;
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
    let mut graph = references::Graph::default();
    let mut names = Vec::new();
    let mut section = None;
    let mut blocks = Vec::new();
    for (key, value) in props.iter() {
        let key = key.as_str();
        let (kind, id) = key.split_once('/').unwrap_or((key, ""));
        let value = value.as_text().unwrap_or_default();
        match kind {
            "text" if key == "text" => continue,
            "block" | "section" => {
                let tag = root(value).map_err(|_| error(key, "invalid block XML"))?;
                if !value.starts_with('<') || value.starts_with("<?") {
                    return Err(error(key, "expected a single XML block"));
                }
                graph.scan(key, "body", kind, value)?;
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
                graph.define(key, kind, id)?;
                let bad = || error(key, "invalid DOCX payload");
                let (n, ext) = id.split_once('.').ok_or_else(bad)?;
                n.parse::<u32>().map_err(|_| bad())?;
                let (ct, data) = if kind == "media" {
                    (image_type(ext).ok_or_else(bad)?, value)
                } else {
                    value
                        .strip_prefix("data:")
                        .and_then(|s| s.split_once(";base64,"))
                        .ok_or_else(bad)?
                };
                let data = STANDARD.decode(data).map_err(|_| bad())?;
                if kind == "embeddings" {
                    if !embedded(ext, ct, &data) {
                        return Err(bad());
                    }
                } else if ext != "svg"
                    && !litchi_docx::ImageFormat::detect_from_bytes(&data)
                        .is_some_and(|format| format.mime_type() == ct)
                {
                    return Err(bad());
                }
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
                graph.define(key, kind, id)?;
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
                let expanded;
                let value = if kind == "header" && value.contains(super::LABEL) {
                    let text = label
                        .as_deref()
                        .ok_or_else(|| error(key, "missing watermark text"))?;
                    if !value.contains("PowerPlusWaterMarkObject")
                        || value.matches(" string=").count() != 1
                        || !value.split_once(super::LABEL).is_some_and(|(left, _)| {
                            left.rsplit('<')
                                .next()
                                .is_some_and(|t| t.starts_with("v:textpath "))
                        })
                    {
                        return Err(error(key, "invalid watermark label"));
                    }
                    bytes += text.len().saturating_sub(super::LABEL.len());
                    if bytes > LIMIT {
                        return Err(error("text", "DOCX stories exceed 4194304 bytes"));
                    }
                    used_label = true;
                    expanded = value.replacen(super::LABEL, text, 1);
                    &expanded
                } else {
                    value
                };
                if !root(value).is_ok_and(|name| name == expected) {
                    return Err(error(key, "invalid story XML or root"));
                }
                graph.scan(key, id, kind, value)?;
                if kind != expected {
                    graph.define(key, kind, id)?;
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
            if !allowed_link(target) {
                return Err(error(key, "unsupported hyperlink scheme"));
            }
            TargetMode::External
        } else {
            if !target.starts_with(prefix)
                || !seen.contains(target)
                || (kind != "image" && target.ends_with('x') != (kind == "package"))
            {
                return Err(error(key, "missing or incompatible payload reference"));
            }
            graph.payload(key, target)?;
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
    if label.is_some() && !used_label {
        return Err(error("text", "unused watermark text"));
    }
    graph.finish()?;
    Ok(Admitted { blocks, section })
}

fn allowed_link(link: &str) -> bool {
    let Some((scheme, rest)) = link.split_once(':') else {
        return false;
    };
    !link.contains(['\\', '\r', '\n', '\0'])
        && match scheme.to_ascii_lowercase().as_str() {
            "https" | "http" => rest
                .strip_prefix("//")
                .is_some_and(|s| !s.is_empty() && !s.starts_with('/')),
            "mailto" => rest.contains('@'),
            "about" => rest.starts_with("blank?"),
            _ => false,
        }
}

// Replay only a known file family, with its own signature and directory.
// A package renamed from a macro-enabled format remains ineligible.
fn embedded(ext: &str, ct: &str, data: &[u8]) -> bool {
    if !super::super::ole::content::matches_type(ext, ct) {
        return false;
    }
    let expected = match ext {
        "docx" => super::ct::WML_DOCUMENT_MAIN,
        "xlsx" => super::ct::SML_SHEET_MAIN,
        "pptx" => super::ct::PML_PRESENTATION_MAIN,
        "doc" | "xls" | "ppt" | "bin" => {
            let Ok(ole) = litchi_cfb::OleFile::open_slice(data, Default::default()) else {
                return false;
            };
            let mut found = false;
            for path in ole.list_streams() {
                if path.iter().any(|name| {
                    name.to_ascii_lowercase().contains("vba") || name.eq_ignore_ascii_case("macros")
                }) {
                    return false;
                }
                if let [stream] = path.as_slice() {
                    found |= matches!(
                        (ext, stream.as_str()),
                        ("doc", "WordDocument")
                            | ("xls", "Workbook" | "Book")
                            | ("ppt", "PowerPoint Document")
                            | ("bin", "Equation Native")
                    );
                }
            }
            return found;
        },
        _ => return false,
    };
    let Ok(limits) = litchi_opc::SourceLimits::builder()
        .max_total_part_bytes(64 * 1024 * 1024)
        .and_then(|l| l.build())
    else {
        return false;
    };
    let Ok(pkg) = OpcPackage::from_bytes(data, limits) else {
        return false;
    };
    let safe = |r: &litchi_opc::Relationship| !r.is_external() || allowed_link(r.target_ref());
    pkg.main_document_part()
        .is_ok_and(|p| p.content_type() == expected)
        && pkg.rels().iter().all(safe)
        && pkg.iter_parts().all(|p| {
            let ty = p.content_type().to_ascii_lowercase();
            !ty.contains("macro")
                && !ty.contains("vba")
                && !ty.contains("activex")
                && !ty.contains("oleobject")
                && !p.partname().as_str().to_ascii_lowercase().contains("vba")
                && p.rels().iter().all(safe)
        })
}
