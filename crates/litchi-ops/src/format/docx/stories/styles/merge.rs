//! Splice missing Word definitions into a customized style sheet. Keep
//! everything else, including unrecognized properties, in the target XML.
use super::{Catalog, Result, error};
use crate::{Code, Error};
use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{XmlVersion, events::Event, name::ResolveResult, reader::NsReader};
use std::collections::{HashMap, HashSet};
use std::ops::Range;

#[derive(Default)]
struct Sheet<'a> {
    open: usize,
    close: usize,
    empty: Option<&'a [u8]>,
    defaults: Option<Range<usize>>,
    fields: Vec<(Vec<u8>, Range<usize>)>,
    styles: HashMap<String, &'a [u8]>,
}

fn invalid() -> Error {
    error("styles", "cannot merge the Word style definitions")
}

fn word(ns: &ResolveResult<'_>) -> bool {
    matches!(ns, ResolveResult::Bound(ns) if ns.as_ref() == super::super::WORD.as_bytes() || ns.as_ref() == b"http://purl.oclc.org/ooxml/wordprocessingml/main")
}

impl<'a> Sheet<'a> {
    fn read(xml: &'a [u8], parent: usize) -> Result<Self> {
        let origin = litchi_core::xml::ReaderOrigin::of(xml).skipped();
        let mut reader = NsReader::from_reader(xml);
        let mut sheet = Self::default();
        loop {
            let start = origin + reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|_| invalid())?;
            if start < parent && !matches!(event, Event::Eof) {
                continue;
            }
            let tag = match &event {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::End(_) => {
                    sheet.close = start;
                    return Ok(sheet);
                },
                Event::Eof => return Err(invalid()),
                _ => continue,
            };
            let empty = matches!(event, Event::Empty(_));
            let name = tag.name();
            let (ns, local) = reader.resolver().resolve_element(name);
            let known = word(&ns);
            if sheet.open == 0 {
                if !known || (parent == 0 && local.as_ref() != b"styles") {
                    return Err(invalid());
                }
                sheet.open = origin + reader.buffer_position() as usize;
                if empty {
                    sheet.empty = Some(&xml[start + 1..start + 1 + name.as_ref().len()]);
                    sheet.close = sheet.open;
                    return Ok(sheet);
                }
                continue;
            }
            let style = parent == 0 && known && local.as_ref() == b"style";
            let defaults = known && local.as_ref() == b"docDefaults";
            let mut id = None;
            if style {
                for a in tag.checked_attributes() {
                    let a = a.map_err(|_| invalid())?;
                    let (ns, local) = reader.resolver().resolve_attribute(a.key);
                    if local.as_ref() == b"styleId"
                        && (word(&ns) || matches!(ns, ResolveResult::Unbound))
                    {
                        id = Some(
                            a.decoded_and_normalized_value(
                                XmlVersion::Explicit1_0,
                                reader.decoder(),
                            )
                            .map_err(|_| invalid())?
                            .into_owned(),
                        );
                    }
                }
            }
            if !empty {
                reader.read_to_end(name).map_err(|_| invalid())?;
            }
            let span = start..(origin + reader.buffer_position() as usize);
            if let Some(id) = id {
                sheet.styles.entry(id).or_insert(&xml[span]);
            } else if defaults {
                sheet.defaults = Some(span);
            } else if parent != 0 && known {
                sheet.fields.push((local.as_ref().to_vec(), span));
            }
        }
    }
    fn begin(&self, result: &mut Vec<u8>, xml: &[u8], start: usize) {
        result.extend_from_slice(&xml[start..self.open]);
        if self.empty.is_some() {
            result.truncate(result.len() - 2);
            result.push(b'>');
        }
    }
    fn finish(&self, result: &mut Vec<u8>) {
        if let Some(name) = self.empty {
            result.extend_from_slice(b"</");
            result.extend_from_slice(name);
            result.push(b'>');
        }
    }
    fn bindings(&self, src: &[u8], target: &Self, dst: &[u8]) -> Result<InScopeNamespaces> {
        let scope = |xml, offset| {
            InScopeNamespaces::at_offset(xml, offset, &Limits::default()).map_err(|_| invalid())
        };
        let inherited = scope(src, self.open)?;
        let known = scope(dst, target.open)?;
        Ok(InScopeNamespaces::from_declarations(
            inherited
                .iter()
                .filter(|(prefix, uri)| known.namespace(prefix) != Some(*uri))
                .map(|(p, n)| (p.into(), n.into()))
                .collect(),
        ))
    }
}

// Only descend through docDefaults, its two default containers and the
// direct property lists. Never merge individual attributes of a property.
fn fill(
    out: &mut Vec<u8>,
    dst: &[u8],
    old: Range<usize>,
    src: &[u8],
    new: Range<usize>,
    depth: u8,
) -> Result<()> {
    if dst[old.clone()] == src[new.clone()] {
        out.extend_from_slice(&dst[old]);
        return Ok(());
    }
    let target = Sheet::read(dst, old.start)?;
    let source = Sheet::read(src, new.start)?;
    let bindings = source.bindings(src, &target, dst)?;
    if source.fields.is_empty() {
        out.extend_from_slice(&dst[old]);
        return Ok(());
    }
    target.begin(out, dst, old.start);
    let mut copied = target.open;
    if depth == 0
        && !target.fields.iter().any(|(n, _)| n == b"rPrDefault")
        && let Some((_, span)) = source.fields.iter().find(|(n, _)| n == b"rPrDefault")
    {
        let fragment = bindings
            .make_self_contained(&src[span.clone()], &Limits::default())
            .map_err(|_| invalid())?;
        out.extend_from_slice(&fragment);
    }
    let mut seen = HashSet::new();
    for (name, span) in &target.fields {
        if !seen.insert(name.as_slice()) {
            continue;
        }
        if depth < 2
            && matches!(
                name.as_slice(),
                b"rPrDefault" | b"pPrDefault" | b"rPr" | b"pPr"
            )
            && let Some((_, other)) = source.fields.iter().find(|(k, _)| k == name)
        {
            out.extend_from_slice(&dst[copied..span.start]);
            fill(out, dst, span.clone(), src, other.clone(), depth + 1)?;
            copied = span.end;
        }
    }
    out.extend_from_slice(&dst[copied..target.close]);
    for (name, span) in source.fields {
        if name != b"rPrDefault" && !seen.contains(name.as_slice()) {
            let fragment = bindings
                .make_self_contained(&src[span], &Limits::default())
                .map_err(|_| invalid())?;
            out.extend_from_slice(&fragment);
        }
    }
    target.finish(out);
    out.extend_from_slice(&dst[target.close..old.end]);
    Ok(())
}

pub(super) fn missing(
    current: &Catalog,
    incoming: &Catalog,
    warnings: &mut Vec<Error>,
) -> Result<Option<Vec<u8>>> {
    let xml = current.xml();
    let target = Sheet::read(xml, 0)?;
    let source = Sheet::read(incoming.xml(), 0)?;
    let declarations = source.bindings(incoming.xml(), &target, xml)?;
    let mut result = Vec::new();
    let append = |result: &mut Vec<u8>, fragment: &[u8]| -> Result<()> {
        let bound = declarations
            .make_self_contained(fragment, &Limits::default())
            .map_err(|_| invalid())?;
        result.extend_from_slice(&bound);
        Ok(())
    };
    target.begin(&mut result, xml, 0);
    let mut copied = target.open;
    if let Some(defaults) = source.defaults {
        if let Some(old) = target.defaults.clone() {
            result.extend_from_slice(&xml[copied..old.start]);
            copied = old.end;
            fill(&mut result, xml, old, incoming.xml(), defaults, 0)?;
        } else {
            append(&mut result, &incoming.xml()[defaults])?;
        }
    }
    result.extend_from_slice(&xml[copied..target.close]);
    let mut names = HashMap::new();
    for entry in current.entries() {
        if let Some(name) = entry.name() {
            names.insert(name, entry.id());
        }
    }
    let mut seen = HashSet::new();
    for entry in incoming.entries() {
        let id = entry.id();
        if !seen.insert(id) {
            continue;
        }
        let fragment = source.styles.get(id).ok_or_else(invalid)?;
        let old = target
            .styles
            .get(id)
            .or_else(|| target.styles.get(*names.get(entry.name()?)?));
        if let Some(existing) = old {
            if fragment != existing {
                warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        format!("kept the destination definition of style '{id}'"),
                    )
                    .with_property_wire("styles"),
                );
            }
        } else {
            append(&mut result, fragment)?;
        }
    }
    target.finish(&mut result);
    result.extend_from_slice(&xml[target.close..]);
    Ok((result != xml).then_some(result))
}
