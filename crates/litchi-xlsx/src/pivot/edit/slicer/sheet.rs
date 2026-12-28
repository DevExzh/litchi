//! Remove worksheet-owned controls before checking the remaining pivot users.
use super::{SLICERS_RELATIONSHIP_TYPE, Staged, cache, links, sheet_views, unsupported};
use crate::error::{Result, invalid};
use crate::part_edit::{WorksheetLayout, exclusively_owned_drawing, remove_unreferenced};
use litchi_opc::PackURI;
use litchi_spreadsheet_drawing::objects::drawing_of;
use std::collections::HashSet;

pub(in crate::pivot::edit) fn detach(
    stage: &mut Staged,
    owner: &PackURI,
    released: &mut HashSet<String>,
) -> Result<()> {
    let rels = stage.opc().get_part(owner)?.rels();
    if !rels
        .iter()
        .any(|r| r.reltype() == SLICERS_RELATIONSHIP_TYPE)
    {
        return Ok(());
    }
    let drawing = drawing_of(rels)?;
    let tables = cache::tables(stage)?;
    let mut parts = Vec::new();
    sheet_views(stage, owner, &mut |uri, views| {
        for view in views {
            if tables.contains(&crate::sheet::key(&view.cache)) {
                return Err(unsupported("remove", "the sheet contains a table slicer"));
            }
            released.insert(view.cache);
        }
        parts.push(uri);
        Ok(true)
    })?;
    for uri in parts {
        links::link(stage, owner, &uri, false, false)?;
    }
    // Only this sheet's drawing is leaving. A link to a drawing in use
    // elsewhere must never remove its anchors.
    if let Some(uri) = drawing
        && exclusively_owned_drawing(stage.opc(), owner, &uri)?
    {
        let sheet = stage.blob(owner)?;
        let layout = WorksheetLayout::scan(sheet)?;
        let bytes = layout
            .remove_child(sheet, "drawing")
            .ok_or_else(|| invalid("missing slicer drawing"))?;
        stage.replace_blob(owner, bytes)?;
        for id in super::super::remove::links(stage.opc().get_part(owner)?.rels(), &uri) {
            stage.opc_mut()?.get_part_mut(owner)?.rels_mut().remove(&id);
        }
        remove_unreferenced(stage.opc_mut()?, &uri);
        stage.touch(&uri);
    }
    Ok(())
}

pub(in crate::pivot::edit) fn release(stage: &mut Staged, names: HashSet<String>) -> Result<()> {
    for name in names {
        cache::release(stage, &name)?;
    }
    Ok(())
}
