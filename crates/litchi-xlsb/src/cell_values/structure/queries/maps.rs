//! Workbook XML map connections, including the IDs on single-cell lists.

use super::{
    HashMap, LIST_CONNECTION, OpcPackage, PackURI, Records, Result, children, field, kind,
};
use litchi_ooxml_common::{spreadsheet_xml_maps as maps, xml::attributes::BytesStartExt as _};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
};
use std::borrow::Cow;
use std::ops::Range;

#[cold]
fn unresolved() -> super::Error {
    children::unsupported(
        "an XML map's connection cannot be identified. Check the map in Excel before deleting the sheet",
    )
}

pub(super) struct Bindings<'a> {
    xml: Cow<'a, [u8]>,
    uri: PackURI,
    fields: Vec<(u32, Range<usize>)>,
}

impl<'a> Bindings<'a> {
    #[cold]
    pub(super) fn read(
        package: &'a OpcPackage,
        ids: &mut HashMap<u32, u32>,
    ) -> Result<Option<Self>> {
        let mut links = package
            .main_document_part()?
            .rels()
            .iter()
            .filter(|rel| matches!(rel.reltype(), maps::REL | maps::STRICT_REL));
        let Some(link) = links.next() else {
            return Ok(None);
        };
        if link.is_external() || links.next().is_some() {
            return Err(unresolved());
        }
        let uri = link.target_partname()?;
        let xml = crate::package::utils::xml_for_scan(package.get_part(&uri)?.blob())?;
        let source = xml.as_ref();
        if !source.contains(&0)
            && !source
                .windows(b"ConnectionID".len())
                .any(|w| w == b"ConnectionID")
        {
            return Ok(None);
        }
        let mut fields = Vec::new();
        let mut reader = litchi_opc::xml_namespace::NsReader::strict(source);
        let mut depth = 0;
        loop {
            let (ns, event) = reader
                .read_resolved_event()
                .map_err(|_error| unresolved())?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    // Schema and binding payloads may contain lookalike attributes.
                    let local = tag.local_name();
                    if !matches!(
                        ns,
                        ResolveResult::Bound(Namespace(maps::NS | maps::STRICT_NS))
                    ) || !matches!(
                        (depth, local.as_ref()),
                        (0, b"MapInfo") | (1, b"Map") | (2, b"DataBinding")
                    ) {
                        if depth == 0 || (depth < 3 && local.as_ref() == b"AlternateContent") {
                            return Err(unresolved());
                        }
                        if !empty {
                            reader
                                .read_to_end(tag.name())
                                .map_err(|_error| unresolved())?;
                        }
                        continue;
                    }
                    if depth == 2 {
                        for attr in tag.checked_attributes() {
                            let attr = attr.map_err(|_error| unresolved())?;
                            if attr.key.as_ref() != b"ConnectionID" {
                                continue;
                            }
                            let id = attr
                                .decoded_and_normalized_value(
                                    quick_xml::XmlVersion::Implicit1_0,
                                    reader.decoder(),
                                )
                                .map_err(|_error| unresolved())?
                                .trim()
                                .parse::<u32>()
                                .map_err(|_error| unresolved())?;
                            if fields.len() >= maps::MAX_MAPS {
                                return Err(unresolved());
                            }
                            let at = (attr.value.as_ptr() as usize)
                                .checked_sub(source.as_ptr() as usize)
                                .ok_or_else(unresolved)?;
                            let end = at
                                .checked_add(attr.value.len())
                                .filter(|end| *end <= source.len())
                                .ok_or_else(unresolved)?;
                            *ids.get_mut(&id).ok_or_else(unresolved)? = id;
                            fields.push((id, at..end));
                        }
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(_) => depth -= 1,
                Event::Eof => break,
                Event::Text(_)
                | Event::CData(_)
                | Event::GeneralRef(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::DocType(_)
                | Event::Comment(_) => {},
            }
        }
        Ok(Some(Self { uri, xml, fields }))
    }

    pub(super) fn rebase(
        self,
        ids: &HashMap<u32, u32>,
        replacements: &mut Vec<(PackURI, Vec<u8>)>,
    ) -> Result<()> {
        let source = self.xml.as_ref();
        let mut output = Vec::new();
        let mut from = 0;
        for (old, span) in self.fields {
            let new = *ids.get(&old).ok_or_else(unresolved)?;
            if new != old {
                output.extend_from_slice(&source[from..span.start]);
                output.extend_from_slice(new.to_string().as_bytes());
                from = span.end;
            }
        }
        if from != 0 {
            output.extend_from_slice(&source[from..]);
            // OPC accepts newly authored XML in UTF-8. A changed map is
            // already decoded, so only its declaration needs adjusting.
            if matches!(self.xml, Cow::Owned(_)) && output.starts_with(b"<?xml") {
                let end = output
                    .iter()
                    .position(|&b| b == b'>')
                    .ok_or_else(unresolved)?;
                for encoding in [b"UTF-16LE".as_slice(), b"UTF-16BE", b"UTF-16"] {
                    if let Some(i) = output[..end]
                        .windows(encoding.len())
                        .position(|w| w.eq_ignore_ascii_case(encoding))
                    {
                        output.splice(i..i + encoding.len(), b"UTF-8".iter().copied());
                        break;
                    }
                }
            }
            replacements.push((self.uri, output));
        }
        Ok(())
    }
}

pub(super) fn single_cells<'a>(
    data: &[u8],
    limits: crate::raw::Limits,
    ids: &mut HashMap<u32, u32>,
    uri: &'a PackURI,
    fields: &mut Vec<(&'a PackURI, u32, usize)>,
) -> Result<()> {
    let mut records = Records::new(data, limits);
    let mut wrappers = 0usize;
    while let Some(item) = records.next() {
        let item = item?;
        match item.kind() {
            kind::AC_BEGIN | kind::FRT_BEGIN => wrappers += 1,
            kind::AC_END | kind::FRT_END => {
                wrappers = wrappers.checked_sub(1).ok_or_else(unresolved)?
            },
            kind::BEGIN_LIST if wrappers == 0 => {
                let id = field(item.payload(), LIST_CONNECTION)?;
                if id != 0 {
                    *ids.get_mut(&id).ok_or_else(unresolved)? = id;
                    fields.push((uri, id, records.offset() - item.len() + LIST_CONNECTION));
                }
            },
            _ => {},
        }
    }
    if wrappers != 0 {
        return Err(unresolved());
    }
    Ok(())
}
