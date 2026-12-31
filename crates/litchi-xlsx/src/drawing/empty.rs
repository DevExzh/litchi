//! Release the worksheet drawing when its last anchor goes away.

use crate::error::Result;
use crate::part_edit::{Staged, WorksheetLayout, core_edit_names, exclusively_owned};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::events::Event;

pub(super) fn release(stage: &mut Staged, sheet: usize, drawing: &PackURI) -> Result<()> {
    let owner = stage.worksheet(sheet)?;
    if unlink(stage.opc_mut()?, &owner, drawing)? {
        stage.touch(&owner);
    }
    Ok(())
}

/// The caller already records changes to the drawing. Return whether the
/// worksheet also changed. Keep ambiguous owners and producer extensions.
pub(crate) fn unlink(opc: &mut OpcPackage, owner: &PackURI, drawing: &PackURI) -> Result<bool> {
    let part = opc.get_part(drawing)?;
    if !part.rels().is_empty() || !bare(part.blob(), b"wsDr") {
        return Ok(false);
    }
    let stored = part.partname().clone();
    let sheet = opc.get_part(owner)?;
    let xml = sheet.blob();
    let body = xml.strip_prefix(b"\xef\xbb\xbf").unwrap_or(xml);
    let Ok(Some(id)) = core_edit_names(body, &[b"drawing"]) else {
        return Ok(false);
    };
    let Ok(layout) = WorksheetLayout::for_settings(body) else {
        return Ok(false);
    };
    let Some(child) = layout.child("drawing") else {
        return Ok(false);
    };
    if !bare(&body[child.span.clone()], b"drawing")
        || !sheet
            .rels()
            .get(&id)
            .and_then(|r| r.target_partname().ok())
            .is_some_and(|t| t.is_equivalent_to(drawing))
        || !matches!(exclusively_owned(opc, [owner, drawing]), Ok(true))
    {
        return Ok(false);
    }
    let mark = xml.len() - body.len();
    let mut updated = xml.to_vec();
    updated.drain(mark + child.span.start..mark + child.span.end);
    let sheet = opc.get_part_mut(owner)?;
    sheet.set_blob(updated);
    sheet.rels_mut().remove(&id);
    opc.remove_part(&stored);
    Ok(true)
}

// A childless root can still own an extension attribute or a comment.
fn bare(xml: &[u8], name: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(xml);
    reader.config_mut().trim_text(true);
    reader.config_mut().expand_empty_elements = true;
    let mut first = reader.read_event();
    if matches!(first, Ok(Event::Decl(_))) {
        first = reader.read_event();
    }
    let Ok(Event::Start(tag)) = first else {
        return false;
    };
    tag.local_name().as_ref() == name
        && tag.checked_attributes().all(|a| {
            a.is_ok_and(|a| {
                a.key.as_namespace_binding().is_some()
                    || name == b"drawing" && a.key.local_name().as_ref() == b"id"
            })
        })
        && matches!(reader.read_event(), Ok(Event::End(_)))
        && matches!(reader.read_event(), Ok(Event::Eof))
}
