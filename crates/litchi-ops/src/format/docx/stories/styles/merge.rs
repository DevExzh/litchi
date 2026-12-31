//! Splice missing Word definitions into a customized style sheet. Keep
//! everything else, including unrecognized properties, in the target XML.
use super::{Catalog, Result, error};
use crate::{Code, Error};
use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{XmlVersion, events::Event, name::ResolveResult, reader::NsReader};
use std::collections::{HashMap, HashSet};

#[derive(Default)]
struct Sheet<'a> {
    open: usize,
    close: usize,
    empty: Option<&'a [u8]>,
    defaults: Option<&'a [u8]>,
    styles: HashMap<String, &'a [u8]>,
}

fn invalid() -> Error {
    error("styles", "cannot merge the Word style definitions")
}

fn word(ns: &ResolveResult<'_>) -> bool {
    matches!(ns, ResolveResult::Bound(ns) if ns.as_ref() == super::super::WORD.as_bytes() || ns.as_ref() == b"http://purl.oclc.org/ooxml/wordprocessingml/main")
}

impl<'a> Sheet<'a> {
    fn read(xml: &'a [u8]) -> Result<Self> {
        let mut reader = NsReader::from_reader(xml);
        let mut sheet = Self::default();
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|_| invalid())?;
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
                if !known || local.as_ref() != b"styles" {
                    return Err(invalid());
                }
                sheet.open = reader.buffer_position() as usize;
                if empty {
                    sheet.empty = Some(&xml[start + 1..start + 1 + name.as_ref().len()]);
                    sheet.close = sheet.open;
                    return Ok(sheet);
                }
                continue;
            }
            let style = known && local.as_ref() == b"style";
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
            let fragment = &xml[start..reader.buffer_position() as usize];
            if let Some(id) = id {
                sheet.styles.entry(id).or_insert(fragment);
            } else if defaults {
                sheet.defaults = Some(fragment);
            }
        }
    }
}

pub(super) fn missing(
    current: &Catalog,
    incoming: &Catalog,
    warnings: &mut Vec<Error>,
) -> Result<Option<Vec<u8>>> {
    let xml = current.xml();
    let target = Sheet::read(xml)?;
    let source = Sheet::read(incoming.xml())?;
    let scope = |xml, offset| {
        InScopeNamespaces::at_offset(xml, offset, &Limits::default()).map_err(|_| invalid())
    };
    let inherited = scope(incoming.xml(), source.open)?;
    let known = scope(xml, target.open)?;
    let declarations = InScopeNamespaces::from_declarations(
        inherited
            .iter()
            .filter(|(prefix, uri)| known.namespace(prefix) != Some(*uri))
            .map(|(p, n)| (p.into(), n.into()))
            .collect(),
    );
    let mut result = Vec::new();
    let append = |result: &mut Vec<u8>, fragment: &[u8]| -> Result<()> {
        let bound = declarations
            .make_self_contained(fragment, &Limits::default())
            .map_err(|_| invalid())?;
        result.extend_from_slice(&bound);
        Ok(())
    };
    result.extend_from_slice(&xml[..target.open]);
    if target.empty.is_some() {
        result.truncate(target.open - 2);
        result.push(b'>');
    }
    if target.defaults.is_none()
        && let Some(defaults) = source.defaults
    {
        append(&mut result, defaults)?;
    }
    result.extend_from_slice(&xml[target.open..target.close]);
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
    if let Some(name) = target.empty {
        result.extend_from_slice(b"</");
        result.extend_from_slice(name);
        result.push(b'>');
    }
    result.extend_from_slice(&xml[target.close..]);
    Ok((result != xml).then_some(result))
}
