//! XML dependencies beside the BIFF12 sheet catalog.

use super::{Error, PackURI, Result, excel_name_eq};
use litchi_ooxml_common::xml::{
    attributes::BytesStartExt as _,
    sheet_name::{self, Rename},
};
use quick_xml::events::Event;

pub(super) fn blocked(uri: &PackURI) -> Error {
    Error::GridDependency {
        reason: format!(
            "redirect the sheet reference in {} in Excel before editing this sheet",
            uri.as_str()
        )
        .into_boxed_str(),
        placement: false,
    }
}

pub(super) fn rename(
    uri: &PackURI,
    data: &[u8],
    renames: &[Rename<'_>],
) -> Result<Option<Vec<u8>>> {
    let xml = crate::package::utils::xml_for_scan(data)?;
    let mut changed = sheet_name::rewrite(&xml, renames, &[], excel_name_eq).map_err(|error| {
        if matches!(error, sheet_name::Error::Blocked(_)) {
            blocked(uri)
        } else {
            error.into()
        }
    })?;
    if let Some(updated) = text_links(uri, changed.as_deref().unwrap_or(&xml), renames)? {
        changed = Some(updated);
    }
    // Keep the original byte order, BOM and declaration together.
    if let Some(bytes) = &changed
        && matches!(xml, std::borrow::Cow::Owned(_))
    {
        let text = std::str::from_utf8(bytes).map_err(|_error| blocked(uri))?;
        let mut encoded = data[..2].to_vec();
        for ch in text.encode_utf16() {
            encoded.extend(if data[0] == 0xff {
                ch.to_le_bytes()
            } else {
                ch.to_be_bytes()
            });
        }
        return Ok(Some(encoded));
    }
    Ok(changed)
}

// A shape's text link is a sheet-qualified address, including inside
// alternate drawings. Splice the attribute value in every matching branch.
pub(super) fn text_links(
    uri: &PackURI,
    xml: &[u8],
    renames: &[Rename<'_>],
) -> Result<Option<Vec<u8>>> {
    if memchr::memmem::find(xml, b"textlink").is_none() {
        return Ok(None);
    }
    let mut reader = quick_xml::reader::NsReader::from_reader(xml);
    let mut out = Vec::new();
    let mut from = 0;
    loop {
        let decoder = reader.decoder();
        let (ns, ev) = reader
            .read_resolved_event()
            .map_err(|_error| blocked(uri))?;
        if matches!(ev, Event::Eof) {
            break;
        }
        let (Event::Start(tag) | Event::Empty(tag)) = ev else {
            continue;
        };
        if tag.local_name().as_ref() != b"sp" || !super::super::drawing_transfer::xdr(&ns) {
            continue;
        }
        for attr in tag.checked_attributes() {
            let attr = attr.map_err(|_error| blocked(uri))?;
            if attr.key.as_ref() != b"textlink" {
                continue;
            }
            let value = attr
                .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, decoder)
                .map_err(|_error| blocked(uri))?;
            let (prefix, formula) = value
                .strip_prefix('=')
                .map_or(("", value.as_ref()), |v| ("=", v));
            if formula.starts_with('[') && !formula.starts_with("[0]") {
                continue;
            }
            let (Some(name), address) = litchi_sheet::names::split_pivot_source_name(formula)
            else {
                continue;
            };
            let local = name.strip_prefix("[0]").unwrap_or(&name);
            let Some(new) = renames.iter().find(|r| excel_name_eq(local, r.before)) else {
                continue;
            };
            let start = (attr.value.as_ptr() as usize)
                .checked_sub(xml.as_ptr() as usize)
                .ok_or_else(|| blocked(uri))?;
            out.extend_from_slice(xml.get(from..start).ok_or_else(|| blocked(uri))?);
            let sheet = if formula.starts_with("[0]") || name.starts_with("[0]") {
                format!("'[0]{}'", new.after.replace('\'', "''")).into()
            } else {
                litchi_core::selector::quoted_sheet_name(new.after)
            };
            out.extend_from_slice(
                quick_xml::escape::escape(format!("{prefix}{sheet}!{address}")).as_bytes(),
            );
            from = start + attr.value.len();
        }
    }
    if from == 0 {
        return Ok(None);
    }
    out.extend_from_slice(xml.get(from..).ok_or_else(|| blocked(uri))?);
    Ok(Some(out))
}
