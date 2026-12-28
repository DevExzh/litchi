//! The AlternateContent frame names the slicer view, not the cache.
use super::{Address, Element, Result, bad, unsupported};
use crate::drawing::edit::Edit;
use crate::drawing::edit::Limits;
use crate::error::malformed;
use crate::sheet::settings::attrs;
use litchi_spreadsheet_drawing::{chart::frames, objects};
use std::collections::HashMap;

const NS: &str = "http://schemas.microsoft.com/office/drawing/2010/slicer";

type Visitor<'a> = dyn FnMut(usize, &Element, &Element, &Element) -> Result<()> + 'a;

fn visit(xml: &[u8], f: &mut Visitor<'_>) -> Result<()> {
    if memchr::memmem::find(xml, NS.as_bytes()).is_none() {
        return Ok(());
    }
    // Skip the unrelated pictures and shapes without building their trees.
    use quick_xml::events::Event;
    let mark = super::super::tree::mark(xml);
    let mut reader = quick_xml::Reader::from_reader(&xml[mark..]);
    loop {
        let start = mark + reader.buffer_position() as usize;
        match reader.read_event().map_err(malformed)? {
            Event::Start(tag)
                if matches!(
                    tag.local_name().as_ref(),
                    b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor"
                ) =>
            {
                reader.read_to_end(tag.name()).map_err(malformed)?;
            },
            Event::Eof => break,
            _ => continue,
        }
        let bytes = &xml[start..mark + reader.buffer_position() as usize];
        if memchr::memmem::find(bytes, NS.as_bytes()).is_none() {
            continue;
        }
        let anchor = Element::parse(bytes)?;
        let Some(frame) = anchor
            .child("AlternateContent")
            .and_then(|e| e.child("Choice"))
            .and_then(|e| e.child("graphicFrame"))
        else {
            continue;
        };
        let Some(data) = frame
            .child("graphic")
            .and_then(|e| e.child("graphicData"))
            .filter(|e| e.attr("uri") == Some(NS))
        else {
            continue;
        };
        if let Some(slicer) = data.child("slicer")
            && let Some(title) = frame
                .child("nvGraphicFramePr")
                .and_then(|e| e.child("cNvPr"))
        {
            f(start, &anchor, title, slicer)?;
        }
    }
    Ok(())
}

fn frame(start: usize, anchor: &Element) -> frames::Frame {
    frames::Frame {
        anchor: start..start + anchor.span.end,
        relationship_id: String::new(),
    }
}

pub(crate) fn positions(xml: &[u8]) -> Result<HashMap<String, (Address, bool)>> {
    let mut result = HashMap::new();
    visit(xml, &mut |start, anchor, _, view| {
        if let Some(name) = view.attr("name")
            && let Ok(Some(at)) = frames::anchor_of(xml, &frame(start, anchor))
            && let Ok(cell) = Address::at(at.from_row, at.from_col)
        {
            let standard = at.to_col.checked_sub(at.from_col) == Some(3)
                && at.to_row.checked_sub(at.from_row) == Some(13)
                && [
                    at.from_col_offset,
                    at.from_row_offset,
                    at.to_col_offset,
                    at.to_row_offset,
                ] == [0; 4];
            result.insert(name.to_owned(), (cell, standard));
        }
        Ok(())
    })?;
    Ok(result)
}

pub(super) fn add(edit: &mut Edit, sheet: usize, name: &str, at: Address) -> Result<()> {
    let uri = edit.drawing(sheet)?;
    edit.checked_drawing(sheet)?;
    let stage = &mut edit.staged;
    let xml = stage.blob(&uri)?;
    let limits = Limits::from_source_limits(stage.opc().read_limits());
    let id = objects::next_id(xml, &limits)?;
    let (x, y) = (at.column().get(), at.row().get());
    if x + 3 >= 16384 || y + 13 >= 1048576 {
        return Err(bad(
            "position",
            "the slicer would extend beyond the worksheet",
        ));
    }
    let name = quick_xml::escape::escape(name);
    let anchor = format!(
        concat!(
            r#"<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" editAs="oneCell">"#,
            "<xdr:from><xdr:col>{}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
            "<xdr:to><xdr:col>{}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">"#,
            r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{}" name="{}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"#,
            r#"<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{}"><sle:slicer xmlns:sle="{}" name="{}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>"#,
            r#"<mc:Fallback><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>"#,
            r#"<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Slicer</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>"#
        ),
        x,
        y,
        x + 3,
        y + 13,
        id,
        name,
        NS,
        NS,
        name
    );
    stage.replace_blob(&uri, objects::append(xml, &anchor, &limits)?)?;
    Ok(())
}

pub(super) fn change(
    edit: &mut Edit,
    sheet: usize,
    old: &str,
    new: Option<&str>,
    at: Option<Address>,
    locked: bool,
) -> Result<bool> {
    let uri = edit.checked_drawing(sheet)?;
    let xml = edit.staged.blob(&uri)?;
    let mut found = None;
    visit(xml, &mut |start, anchor, title, view| {
        if view.attr("name") == Some(old) {
            if found.is_some() {
                return Err(unsupported("name", "ambiguous slicer drawing"));
            }
            let span = |e: &Element| start + e.span.start..start + e.span.end;
            found = Some((
                frame(start, anchor),
                span(title),
                span(view),
                title.attr("name") == new,
            ));
        }
        Ok(())
    })?;
    let (mut f, title, view, same) =
        found.ok_or_else(|| unsupported("name", "missing slicer drawing"))?;
    let mut bytes = xml.to_vec();
    if let Some(name) = new {
        if name != old || !same {
            // Both tags follow the two markers. Rename first so the move
            // can change their byte offsets without a second drawing scan.
            for span in [view, title] {
                let tag = attrs(&bytes[span.clone()], &[("name", Some(name.to_owned()))])?;
                bytes.splice(span, tag);
            }
            f.anchor.end = bytes.len() - (xml.len() - f.anchor.end);
        }
        if let Some(at) = at {
            let error = || unsupported("position", "the slicer needs a two-cell anchor");
            let mut a = frames::anchor_of(&bytes, &f)?.ok_or_else(error)?;
            let (x, y) = (at.column().get(), at.row().get());
            if (x, y) != (a.from_col, a.from_row) {
                if locked {
                    return Err(unsupported("position", "the slicer position is locked"));
                }
                a.to_col = a
                    .to_col
                    .checked_sub(a.from_col)
                    .and_then(|d| d.checked_add(x))
                    .ok_or_else(error)?;
                a.to_row = a
                    .to_row
                    .checked_sub(a.from_row)
                    .and_then(|d| d.checked_add(y))
                    .ok_or_else(error)?;
                a.from_col = x;
                a.from_row = y;
                bytes = frames::move_frame(&bytes, &f, &a)
                    .map_err(|_| bad("position", "invalid slicer position"))?
                    .ok_or_else(error)?;
            }
        }
    } else {
        bytes.drain(f.anchor);
    }
    edit.staged.replace_blob(&uri, bytes)
}
