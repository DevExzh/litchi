//! Semantic equality of formatting XML targeted by a lexical edit.

use crate::{Error, Result};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::NamespaceResolver;

fn attributes(
    tag: &BytesStart<'_>,
    drawing: bool,
    resolved: bool,
) -> Result<Vec<(Vec<u8>, String)>> {
    let mut values = Vec::new();
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
        // With a real resolver the expanded names account for local DrawingML bindings.
        if resolved && drawing && attr.key.as_namespace_binding().is_some() {
            continue;
        }
        let value = if drawing && attr.key.prefix().is_none() {
            litchi_drawingml::lexical::decode(tag.local_name().as_ref(), &attr, tag.decoder())?
        } else {
            attr.decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, tag.decoder())
                .map_err(|e| Error::Xml(e.to_string()))?
        };
        values.push((attr.key.as_ref().to_vec(), value.into_owned()));
    }
    values.sort_unstable_by(|a, b| a.0.cmp(&b.0));
    Ok(values)
}

/// Compare property fragments in lockstep. Expanded names identify elements,
/// and their native scalar domains determine attribute equality.
pub(super) fn same_property_element(
    old: &[u8],
    new: &[u8],
    scope: Option<&NamespaceResolver>,
) -> Result<bool> {
    use quick_xml::name::ResolveResult;
    use quick_xml::reader::NsReader;
    if old == new {
        return Ok(true);
    }
    let reader = |xml| {
        let mut r = NsReader::from_reader(xml);
        if let Some(scope) = scope {
            *r.resolver_mut() = scope.clone();
        }
        r.config_mut().expand_empty_elements = true;
        r
    };
    fn next<'a>(r: &mut NsReader<&'a [u8]>) -> Result<Event<'a>> {
        loop {
            let event = r.read_event()?;
            match &event {
                Event::Comment(_) => {},
                Event::Text(t)
                    if t.as_ref()
                        .iter()
                        .all(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n')) => {},
                _ => return Ok(event),
            }
        }
    }
    let (mut left, mut right) = (reader(old), reader(new));
    loop {
        match (next(&mut left)?, next(&mut right)?) {
            (Event::Start(a), Event::Start(b)) => {
                let (ans, alocal) = left.resolver().resolve_element(a.name());
                let (bns, blocal) = right.resolver().resolve_element(b.name());
                if alocal != blocal || ans != bns {
                    return Ok(false);
                }
                let drawing = match ans {
                    ResolveResult::Bound(ns) => matches!(
                        ns.as_ref(),
                        litchi_ooxml_common::xml::DRAWINGML_NAMESPACE
                            | litchi_ooxml_common::xml::STRICT_DRAWINGML_NAMESPACE
                    ),
                    // Detached fragments without a resolver keep their literal names.
                    _ => a.name() == b.name(),
                };
                let av = attributes(&a, drawing, scope.is_some())?;
                let bv = attributes(&b, drawing, scope.is_some())?;
                if av.len() != bv.len() {
                    return Ok(false);
                }
                for ((ak, av), (bk, bv)) in av.iter().zip(&bv) {
                    if ak != bk
                        || !(av == bv
                            || drawing
                                && litchi_drawingml::lexical::equivalent(
                                    alocal.as_ref(),
                                    ak,
                                    av,
                                    bv,
                                ))
                    {
                        return Ok(false);
                    }
                    if scope.is_some()
                        && ak.contains(&b':')
                        && left
                            .resolver()
                            .resolve_attribute(quick_xml::name::QName(ak))
                            .0
                            != right
                                .resolver()
                                .resolve_attribute(quick_xml::name::QName(bk))
                                .0
                    {
                        return Ok(false);
                    }
                }
            },
            (Event::End(_), Event::End(_)) => {},
            (Event::Eof, Event::Eof) => return Ok(true),
            (a, b) if a == b => {},
            _ => return Ok(false),
        }
    }
}
