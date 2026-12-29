//! Locate only the common slide's creation identifier. A zoom needs no
//! modification IDs or removal information for the slide's other owners.
use super::{
    CREATION_EXTENSION_URI, Element, Error, Event, Id, MAX_XML_BYTES, MAX_XML_DEPTH, NamespaceKind,
    NsReader, Owner, ReaderOrigin, Result, bump_node, expand_empty, id_xml, invalid, is_pml,
    namespace_kind, parse_id, pml_profile, position, replace, unqualified_attribute_value,
};
use crate::opened::{CodecLimitKind, LimitKind};
use rand::TryRng as _;

/// Keep the deepest insertion site on the direct path to a creation ID.
/// `matched` follows open parents along that path. `deepest` also counts
/// closed parents, so a second occurrence at the same depth is ambiguous.
pub(crate) fn ensure_creation(
    package: &mut litchi_opc::OpcPackage,
    name: &litchi_opc::PackURI,
    max: usize,
) -> Result<u32> {
    let xml = package.get_part(name)?.blob();
    let limit = |kind, observed, maximum| Error::Limit {
        kind: LimitKind::Codec(kind),
        observed,
        maximum,
    };
    if xml.len() > MAX_XML_BYTES {
        return Err(limit(CodecLimitKind::XmlBytes, xml.len(), MAX_XML_BYTES));
    }
    let origin = ReaderOrigin::of(xml);
    let mut reader = NsReader::from_reader(xml);
    let (mut depth, mut matched, mut deepest, mut nodes) = (0usize, 0usize, 0usize, 0usize);
    let mut site = None;
    let mut id = None;
    let mut pml = "";
    let malformed = || invalid("invalid slide creation identifier or extension");
    loop {
        let start = position(&reader, origin)?;
        let event = reader.read_event()?;
        let end = position(&reader, origin)?;
        if depth == 0 && deepest != 0 && !matches!(event, Event::Text(_) | Event::Eof) {
            return Err(malformed());
        }
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                bump_node(&mut nodes)?;
                if !empty && depth >= MAX_XML_DEPTH {
                    return Err(limit(CodecLimitKind::XmlDepth, depth + 1, MAX_XML_DEPTH));
                }
                if matched == depth {
                    let ns = namespace_kind(&reader.resolver().resolve_element(e.name()).0);
                    let known = match (depth, e.local_name().as_ref()) {
                        (0, b"sld") => {
                            pml = pml_profile(ns).ok_or_else(malformed)?;
                            true
                        },
                        (0, _) | (5, _) => return Err(malformed()),
                        (1, b"cSld") | (2, b"extLst") => is_pml(ns),
                        (3, b"ext") if is_pml(ns) => {
                            unqualified_attribute_value(&e, b"uri", reader.decoder())?.as_deref()
                                == Some(CREATION_EXTENSION_URI)
                        },
                        (4, b"creationId") if ns == NamespaceKind::P14 => {
                            id = Some(parse_id(&e, reader.decoder())?);
                            true
                        },
                        _ => false,
                    };
                    if known {
                        if depth < deepest {
                            return Err(malformed());
                        }
                        deepest = depth + 1;
                        if depth > 0 && depth < 4 {
                            site = Some(Element {
                                span: start..end,
                                close_start: end,
                                empty,
                            });
                        }
                        if !empty {
                            matched += 1;
                        }
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if depth == matched {
                    if let Some(site) = &mut site
                        && depth == deepest
                        && id.is_none()
                    {
                        site.close_start = start;
                        site.span.end = end;
                    }
                    matched -= 1;
                }
                depth -= 1;
            },
            Event::Text(text) => {
                let decoded = text.decode().map_err(|e| Error::Xml(e.to_string()))?;
                if (depth == 0 || matched == 5) && !decoded.trim().is_empty() {
                    return Err(malformed());
                }
            },
            Event::PI(_) | Event::DocType(_) | Event::Decl(_) if depth != 0 => {
                return Err(malformed());
            },
            Event::GeneralRef(_) | Event::Comment(_) | Event::CData(_) if matched == 5 => {
                return Err(malformed());
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if depth != 0 {
        return Err(malformed());
    }
    if let Some(id) = id {
        return Ok(id.value());
    }
    let site = site.ok_or_else(malformed)?;
    let value = rand::rngs::SysRng
        .try_next_u32()
        .map_err(|e| invalid(e.to_string()))?;
    let mut insert = id_xml(Owner::Slide, Id::new(value));
    if deepest < 4 {
        insert =
            format!(r#"<p:ext xmlns:p="{pml}" uri="{CREATION_EXTENSION_URI}">{insert}</p:ext>"#);
    }
    if deepest < 3 {
        insert = format!(r#"<p:extLst xmlns:p="{pml}">{insert}</p:extLst>"#);
    }
    let next = if site.empty {
        expand_empty(xml, &site, insert.as_bytes())?
    } else {
        replace(xml, site.close_start..site.close_start, insert.as_bytes())?
    };
    if next.len() > max {
        return Err(limit(CodecLimitKind::OutputBytes, next.len(), max));
    }
    package.get_part_mut(name)?.set_blob(next);
    Ok(value)
}
