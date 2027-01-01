//! Relocate each attachment once, then splice all representations by shape id.
use super::{
    OleObjectMarker, collection, legacy_drawing,
    markup::{self, Anchor, Frame, Grid},
    scan, vml, vml_anchor, vml_limits,
    write::markers,
};
use crate::{
    Result,
    ole_objects::OleObjectAnchor,
    part_edit::{Staged, WorksheetLayout},
    workbook::settings::splice,
};
use litchi_opc::PackURI;
use std::{collections::HashMap, ops::Range};

fn unsupported_control() -> crate::Error {
    super::write::unsupported(
        "edit_grid",
        "cannot match worksheet controls to their shapes. Repair the controls in Excel first",
    )
}

fn ambiguous() -> crate::Error {
    super::write::unsupported(
        "edit_grid",
        "cannot match embedded file anchors. Repair or move the objects in Excel first",
    )
}

// A VML form control can own its placement without any worksheet
// control entry. Do not treat an orphaned picture or object as one.
pub(crate) fn legacy_control(xml: &[u8]) -> bool {
    memchr::memmem::find_iter(xml, b"<x:ClientData").any(|at| {
        let body = &xml[at..];
        markup::tag_attribute(body, b"ObjectType").is_some_and(|(_, kind)| {
            kind == "Checkbox" || crate::form_control::ObjectType::parse_token(&kind).is_some()
        })
    })
}

// In VML ClientData the flags disable movement and sizing. An empty
// element means true, but a producer can also spell out a false value.
fn legacy_placement(shape: &[u8], anchor: &mut OleObjectAnchor) -> Result<()> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(shape);
    anchor.move_with_cells = Some(true);
    anchor.size_with_cells = Some(true);
    loop {
        let event = reader.read_event().map_err(|_| ambiguous())?;
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::Eof => return Ok(()),
            _ => continue,
        };
        let field = match tag.name().as_ref() {
            b"x:MoveWithCells" => &mut anchor.move_with_cells,
            b"x:SizeWithCells" => &mut anchor.size_with_cells,
            _ => continue,
        };
        *field = Some(
            !empty && {
                let text = reader.read_text(tag.name()).map_err(|_| ambiguous())?;
                let value = text.trim_ascii();
                value == b"0"
                    || value.eq_ignore_ascii_case(b"f")
                    || value.eq_ignore_ascii_case(b"false")
            },
        );
    }
}

// A fixed object keeps both physical coordinates. For move-only objects
// only the near corner follows the grid. Keeping an index delta would
// resize an object across unequal row heights or column widths.
fn place(
    old: &Grid,
    new: &Grid,
    anchor: &OleObjectAnchor,
    shift: &dyn Fn(&mut OleObjectAnchor) -> Result<()>,
) -> Result<Option<Frame>> {
    let before = old.frame_at(anchor).ok_or_else(ambiguous)?;
    let mut moved = anchor.clone();
    let resize = anchor.size_with_cells == Some(true);
    let fixed = !resize && anchor.move_with_cells != Some(true);
    if !fixed {
        shift(&mut moved)?;
    }
    // Hidden cells can share a physical boundary. Keep the original
    // markers if the edit left both corners in the same place.
    if moved == *anchor && new.frame_at(anchor) == Some(before) {
        return Ok(None);
    }
    if fixed {
        moved.from = new
            .frame_from(Default::default(), (before.left_pt, before.top_pt))
            .anchor
            .to;
    }
    let after = if resize {
        new.frame_at(&moved)
            .filter(|f| {
                before.width_pt == 0.0
                    || before.height_pt == 0.0
                    || (f.width_pt > 0.0 && f.height_pt > 0.0)
            })
            .ok_or_else(|| {
                super::write::unsupported(
                    "edit_grid",
                    "the edit would erase an embedded file. Move or remove it first",
                )
            })?
    } else {
        let mut frame = new.frame_from(
            new.displayed(moved.from),
            (before.width_pt, before.height_pt),
        );
        frame.anchor.from = moved.from;
        frame
    };
    if before == after {
        return Ok(None);
    }
    if !resize
        && new
            .frame_at(&OleObjectAnchor {
                from: after.anchor.from,
                to: after.anchor.to,
                ..moved
            })
            .is_none_or(|actual| {
                (actual.width_pt - after.width_pt).abs() > 0.001
                    || (actual.height_pt - after.height_pt).abs() > 0.001
            })
    {
        return Err(super::write::unsupported(
            "edit_grid",
            "the embedded file would cross the worksheet edge. Move it first",
        ));
    }
    Ok(Some(after))
}

fn patch(
    xml: &[u8],
    span: Range<usize>,
    anchor: &Anchor,
    edits: &mut Vec<(Range<usize>, String)>,
) -> Result<()> {
    for (range, value) in markers(&xml[span.clone()], anchor)? {
        edits.push((span.start + range.start..span.start + range.end, value));
    }
    Ok(())
}

pub(crate) fn relocate(
    staged: &mut Staged,
    sheet: &PackURI,
    name: &str,
    source: &[u8],
    drawing: Option<&PackURI>,
    shift: &dyn Fn(&mut OleObjectAnchor) -> Result<()>,
    sibling: &dyn Fn(&[u8]) -> Result<Option<String>>,
) -> Result<bool> {
    // A shift may move just the control, leaving the grid in its source encoding.
    let decoded = crate::raw::worksheet::encoding::utf8(staged.blob(sheet)?)?;
    let xml = decoded.as_ref();
    let layout = WorksheetLayout::for_settings(xml)?;
    let rels = staged.opc().get_part(sheet)?.rels();
    let objects = if super::present(rels) {
        scan::objects(xml, Some(&layout))?
            .ok_or_else(ambiguous)?
            .objects
    } else {
        Vec::new()
    };
    let control_error = |id| crate::Error::GridDependency {
        part: format!("{sheet} (control shape {id})"),
        reason: "cannot move this form or ActiveX control safely. Move or repair it in Excel first",
    };
    let controls = if layout.child("controls").is_some() {
        scan::controls(xml, rels).map_err(|_| unsupported_control())?
    } else {
        HashMap::new()
    };
    // Use worksheet order for the public path. The drawing parts can list
    // the same shape IDs in a different order. Only look up an ID on error.
    let locate = |id, error: crate::Error| {
        if controls.contains_key(&id) {
            return control_error(id);
        }
        if let crate::Error::Refused(refusal) = &error
            && let Some(i) = objects.iter().position(|object| object.shape_id == id)
        {
            return crate::Error::GridDependency {
                part: format!("{sheet} (/{name}/ole[{}])", i + 1),
                reason: refusal.reason(),
            };
        }
        error
    };
    let mut entries = HashMap::new();
    for entry in collection(xml, &layout)?
        .into_iter()
        .flat_map(|c| c.entries)
    {
        let id = entry.shape_id.ok_or_else(ambiguous)?;
        if entries.insert(id, entry.span).is_some() {
            return Err(locate(id, ambiguous()));
        }
    }
    for (&id, control) in &controls {
        if entries.insert(id, control.span.clone()).is_some() {
            return Err(control_error(id));
        }
    }
    let (_, legacy) = legacy_drawing(staged.opc(), sheet, &layout)?.ok_or_else(|| {
        objects
            .first()
            .map_or_else(unsupported_control, |o| locate(o.shape_id, ambiguous()))
    })?;
    let vml = staged.blob(&legacy)?;
    let mut pictures = HashMap::new();
    let mut standalone = Vec::new();
    let mut other_anchor = false;
    for shape in vml::shapes(vml, &vml_limits(staged.opc()))? {
        if shape.note.is_some() {
            continue;
        }
        let fragment = &vml[shape.span.clone()];
        let Some(id) = markup::vml_shape_id(fragment) else {
            other_anchor |= vml::contains(fragment, b":Anchor");
            continue;
        };
        if !entries.contains_key(&id) {
            if !legacy_control(fragment) {
                other_anchor |= vml::contains(fragment, b":Anchor");
                continue;
            }
            standalone.push(id);
        }
        if pictures.insert(id, shape.span).is_some() {
            return Err(locate(id, ambiguous()));
        }
    }
    if standalone.is_empty() && entries.is_empty() {
        return Err(unsupported_control());
    }
    let dml = drawing
        .map(|part| staged.blob(part))
        .transpose()?
        .unwrap_or_default();
    let mut drawing_edits = Vec::new();
    let mut hidden = HashMap::new();
    for entry in markup::scan_drawing(dml)?.entries {
        if let Some(id) = entry.shape_id
            && entries.contains_key(&id)
        {
            if hidden.insert(id, entry.span).is_some() {
                return Err(locate(id, ambiguous()));
            }
        } else if let Some(part) = drawing {
            let body = &dml[entry.span.clone()];
            let replacement = sibling(body).map_err(|error| {
                let crate::Error::Refused(refusal) = error else {
                    return error;
                };
                let layout = WorksheetLayout::scan(body).ok();
                let reason = match layout {
                    Some(l) if l.child("pic").is_some() => {
                        "cannot shift the picture safely. Move or remove the picture first"
                    },
                    Some(l) if l.child("sp").is_some() => {
                        "cannot shift the shape safely. Move or remove the shape first"
                    },
                    _ => refusal.reason(),
                };
                crate::Error::GridDependency {
                    part: part.to_string(),
                    reason,
                }
            })?;
            if let Some(replacement) = replacement {
                drawing_edits.push((entry.span, replacement));
            }
        }
    }
    let old = Grid::for_relocation(source)?;
    let new = Grid::for_relocation(xml)?;
    let (mut worksheet_edits, mut vml_edits) = (Vec::new(), Vec::new());
    let attachments = objects
        .iter()
        .map(|o| (o.shape_id, o.properties.as_ref().map(|p| &p.anchor)));
    let modern = controls.iter().map(|(&id, c)| (id, c.anchor.as_ref()));
    for (id, stored) in attachments
        .chain(modern)
        .chain(standalone.into_iter().map(|id| (id, None)))
    {
        let missing = || locate(id, ambiguous());
        let at_object = |error| locate(id, error);
        let entry = entries.remove(&id);
        let picture = pictures.remove(&id).ok_or_else(missing)?;
        let shape = &vml[picture.clone()];
        let mut legacy_anchor = vml_anchor(shape).ok_or_else(missing)?;
        let anchor = if let Some(anchor) = stored {
            anchor
        } else {
            legacy_placement(shape, &mut legacy_anchor).map_err(at_object)?;
            &legacy_anchor
        };
        let drawing_span = hidden.remove(&id);
        let Some(mut frame) = place(&old, &new, anchor, shift).map_err(at_object)? else {
            continue;
        };
        if (entry.is_none() || controls.contains_key(&id)) && anchor.size_with_cells != Some(true) {
            new.retain_control_offsets(anchor, &mut frame);
        }
        if stored.is_some() {
            patch(
                xml,
                entry.ok_or_else(missing)?,
                &frame.anchor,
                &mut worksheet_edits,
            )
            .map_err(at_object)?;
        }
        if let Some(span) = drawing_span {
            patch(dml, span, &frame.anchor, &mut drawing_edits).map_err(at_object)?;
        }
        let resized = markup::resize_vml_shape(shape, &frame, true).map_err(at_object)?;
        vml_edits.push((picture, String::from_utf8(resized).map_err(|_| missing())?));
    }
    if !entries.is_empty() {
        return Err(ambiguous());
    }
    if other_anchor {
        return Err(crate::Error::GridDependency {
            part: legacy.to_string(),
            reason: "a separate VML shape also has a cell anchor. Move it first",
        });
    }
    let mut changed =
        !worksheet_edits.is_empty() && staged.replace_blob(sheet, splice(xml, worksheet_edits)?)?;
    for (part, edits) in [(Some(&legacy), vml_edits), (drawing, drawing_edits)] {
        if let Some(part) = part
            && !edits.is_empty()
        {
            changed |= staged.replace_blob(part, splice(staged.blob(part)?, edits)?)?;
        }
    }
    Ok(changed)
}

impl Grid {
    // Excel retains offsets beyond the displayed cell edge. A move-only
    // control can keep its original far marker when both corners translate
    // together without resizing, even across different default font metrics.
    fn retain_control_offsets(&self, old: &OleObjectAnchor, frame: &mut Frame) {
        let from = frame.anchor.from;
        let mut to = old.to;
        to.column = (from.column + to.column).saturating_sub(old.from.column);
        to.row = (from.row + to.row).saturating_sub(old.from.row);
        if to != frame.anchor.to
            && let Some(candidate) = self.frame_at(&OleObjectAnchor { from, to, ..*old })
            && (frame.width_pt - candidate.width_pt).abs() < 0.001
            && (frame.height_pt - candidate.height_pt).abs() < 0.001
        {
            frame.anchor.to = to;
        }
    }

    // Excel keeps the stored offsets but measures each corner only as far
    // as the current cell edge, including when the cell is hidden.
    fn displayed(&self, mut marker: OleObjectMarker) -> OleObjectMarker {
        if marker.row_offset != 0 {
            marker.row_offset = marker.row_offset.min(self.row_emu(marker.row));
        }
        if marker.column_offset != 0 {
            marker.column_offset = marker.column_offset.min(self.column_emu(marker.column));
        }
        marker
    }

    fn frame_at(&self, a: &OleObjectAnchor) -> Option<Frame> {
        use super::markup::EMU_PER_POINT;
        let pos = |m: OleObjectMarker| {
            if m.row >= litchi_sheet::ROWS
                || m.column >= litchi_sheet::COLUMNS
                || !(0..=i64::from(i32::MAX)).contains(&m.row_offset)
                || !(0..=i64::from(i32::MAX)).contains(&m.column_offset)
            {
                return None;
            }
            let m = self.displayed(m);
            let (x, y) = self.offset_pt(m.column, m.row);
            Some((
                x + m.column_offset as f64 / EMU_PER_POINT,
                y + m.row_offset as f64 / EMU_PER_POINT,
            ))
        };
        let (left_pt, top_pt) = pos(a.from)?;
        let (right, bottom) = pos(a.to)?;
        (right >= left_pt && bottom >= top_pt).then_some(Frame {
            anchor: Anchor {
                from: a.from,
                to: a.to,
            },
            left_pt,
            top_pt,
            width_pt: right - left_pt,
            height_pt: bottom - top_pt,
        })
    }
}
