//! Closed batch grammar. Capture checks the exact properties it emits.
//! Replay stages the same validated parts in a private OPC edit.
use super::{
    Arc, BlobPart, Code, Engine, Error, LIMIT, MAX_PARTS, OpcPackage, PARTS, PackURI, Props,
    Result, STANDARD, TargetMode, image_type, part, relate, rt,
};
use std::collections::HashSet;
mod references;
mod svg;
pub(super) use references::capture;
use std::borrow::Cow;

pub(super) struct Admitted<'a> {
    pub blocks: Vec<Option<(&'a str, Cow<'a, str>)>>,
    pub section: Option<Cow<'a, str>>,
    pub warnings: Vec<Error>,
    pub merged: usize,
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
    lists: Option<&std::collections::HashMap<i64, i64>>,
    append: bool,
) -> Result<Admitted<'a>> {
    let mut seen = HashSet::new();
    let mut warnings = Vec::new();
    let mut merged = 0;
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
    // Capture only validates. Replay compares all three parts against
    // the same blank package, even if earlier items customized the target.
    let fresh = if opc.is_some() && seen.contains("styles") {
        Some(litchi_docx::Package::new()?)
    } else {
        None
    };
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
            "styles" | "theme" | "settings" if key == kind && seen.contains("styles") => {
                let data = match value {
                    "absent" if append => continue,
                    "absent" => None,
                    _ if key == "settings" => Some(Cow::Borrowed(value)),
                    _ => Some(graph.check(key, value, lists)?),
                };
                merged += super::styles::install(
                    opc.as_deref_mut().zip(fresh.as_ref()),
                    key,
                    data.as_deref(),
                    &mut warnings,
                    append,
                )?;
            },
            "block" | "section" => {
                if !value.starts_with('<') || value.starts_with("<?") {
                    return Err(error(key, "expected a single XML block"));
                }
                let value = graph.check(key, value, lists)?;
                if key == "section" {
                    if append {
                        warnings.push(Error::new(
                            Code::UnsupportedProperty,
                            "kept the destination page layout on append. Replay on a blank document to use the original layout",
                        ).with_property_wire(key));
                    } else {
                        section = Some(value);
                    }
                } else if kind == "block" {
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
                    if !crate::format::embedded::admits(ext, ct, &data) {
                        return Err(bad());
                    }
                } else if ext == "svg" {
                    if !litchi_docx::document::NewPicture::is_svg(&data)
                        || !svg::is_contained(&data)
                        || litchi_opc::validate_source_xml_bytes(
                            &part(key)?,
                            &data,
                            Default::default(),
                        )
                        .is_err()
                    {
                        return Err(error(key, "invalid SVG payload"));
                    }
                } else if litchi_docx::ImageFormat::detect_from_bytes(&data)
                    .is_none_or(|format| format.mime_type() != ct)
                {
                    return Err(bad());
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
                                .and_then(|tag| tag.split_ascii_whitespace().next())
                                .is_some_and(|name| name.rsplit(':').next() == Some("textpath"))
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
                let value = graph.check(key, value, lists)?;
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
            graph.payload(key, target);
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
    Ok(Admitted {
        blocks,
        section,
        warnings,
        merged,
    })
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
            "about" => rest
                .get(..6)
                .is_some_and(|start| start.eq_ignore_ascii_case("blank?")),
            _ => false,
        }
}
