//! Bind the selected frame to a fresh storage. Copied slides can share both
//! the original definition and the preview. The ordinary removal pass releases
//! each old definition only after the last frame stops using it.
use super::{
    Error, FillStore, Owner, Refusal, Result, Rewrite, Target, Transaction, retarget, wire,
};
use crate::embedded::object::{ColorFollow, ContainerKind, ExternalObject, ObjectSubtype, editor};
use crate::package::edit::slides::ObjectFrame;
use crate::slide_order::{
    Position,
    add_shape::{Host, next_id},
    blank, next_persist_id,
    objects::filter,
    read_payload_u32,
};
use crate::writer::{
    PictureId,
    chart::{self, ChartFrame, OlePlan},
};
use crate::{RecordType as T, shapes::PictureFrameKind};
use litchi_core::unit::ppt_master_i64_to_emu_i32 as emu;

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "src",
        reason: "select a direct embedded OLE frame with a stored preview, or insert a new object",
    })
}

impl Transaction {
    pub(crate) fn write_ole(
        &mut self,
        slide: Position,
        frame: ObjectFrame,
        file: Option<(&str, &[u8])>,
        preview: Option<&crate::package::edit::PictureSource>,
    ) -> Result<Target> {
        let (reader, index) = self.located(slide)?;
        let page = reader.slide_at(index)?.ok_or_else(unsupported)?;
        let shapes = page.shapes()?;
        let persist = self.working.document.slides()[index].persist_id();
        let before = reader.record_bytes_in_snapshot(persist)?;
        let existing = reader.ole_objects()?;
        let seed = existing.as_ref().map_or(0, |list| list.id_seed);
        let mut list = existing.unwrap_or_else(crate::embedded::object::Collection::empty);
        let old = match frame {
            ObjectFrame::Replace(at) => {
                let shape = shapes.get(at.get()).ok_or_else(unsupported)?;
                let picture = shape
                    .as_picture()
                    .filter(|p| p.frame_kind() == PictureFrameKind::OleObject)
                    .ok_or_else(unsupported)?;
                let id = picture.external_object_id().ok_or_else(unsupported)?;
                let Some(ExternalObject::Object(object)) = list.get(id) else {
                    return Err(unsupported());
                };
                if !matches!(object.kind, ContainerKind::Embedded(_)) {
                    return Err(unsupported());
                }
                let blip = picture.blip_id().map(u32::from);
                let unchanged = if let Some((program, data)) = file {
                    let storage = reader
                        .ole_storage(object.object.persist_id)?
                        .ok_or_else(unsupported)?;
                    object.program_id.as_deref() == Some(program)
                        && match storage.declared_uncompressed_len() {
                            None => storage.stored_bytes() == data,
                            Some(n) => {
                                n as usize == data.len()
                                    && storage.decompressed_bytes(data.len())? == data
                            },
                        }
                } else {
                    true
                };
                Some((at, shape.id(), id, blip, unchanged))
            },
            ObjectFrame::Append(_) => None,
        };
        let store = if let Some(preview) = preview {
            let anchor = match frame {
                ObjectFrame::Append(anchor) => anchor,
                ObjectFrame::Replace(at) => self
                    .working
                    .shape_anchor(Target::new(Position::new(index), at))?,
            };
            Some(FillStore::for_frame(&reader, anchor, preview)?)
        } else {
            None
        };
        let slot = store.as_ref().map(|s| s.slot(0).0);
        let mut doc = self.working.document.bytes().to_vec();
        let mut changes = Vec::new();
        let object_id = if let Some((_, _, id, _, true)) = old {
            id
        } else {
            let (program, bytes) = file.ok_or_else(unsupported)?;
            let persist_id =
                next_persist_id(&self.allocation_base, &self.working, &self.inserted_records)?;
            list.id_seed = seed
                .checked_add(1)
                .filter(|n| *n <= i32::MAX as u32)
                .ok_or_else(|| {
                    super::PackageError::ResourceLimit(
                        "PPT external object identifiers exhausted".into(),
                    )
                })?;
            let subtype = if program.starts_with("Excel.Sheet") {
                ObjectSubtype::Excel
            } else if program.starts_with("Word.Document") {
                ObjectSubtype::WordTable
            } else {
                ObjectSubtype::Default
            };
            let mut object =
                OlePlan::definition(list.id_seed, persist_id, subtype, program, program);
            object.menu_name = Some(program.to_owned());
            if let ContainerKind::Embedded(prefs) = &mut object.kind {
                prefs.color_follow = ColorFollow::None;
                prefs.cannot_lock_server = true;
            }
            list.objects.push(ExternalObject::Object(object));
            doc = editor::replace_or_insert_object_list(
                &doc,
                &list.to_record_bytes(&self.working.limits)?,
            )?;
            changes.push(Rewrite {
                owner: Owner::Persist(persist_id),
                before: [].into(),
                after: chart::ole_storage_record(bytes)
                    .map_err(|_| unsupported())?
                    .into(),
            });
            list.id_seed
        };
        let (after, at) = if let Some((at, shape, previous, blip, _)) = old {
            if previous == object_id && (slot.is_none() || blip == slot) {
                return Ok(Target::new(slide, at));
            }
            let after = crate::hyperlink::edit::rewrite_slide_shape(before, shape, &mut |bytes| {
                let mut out = if previous == object_id {
                    bytes.to_vec()
                } else {
                    rebind(bytes, previous, object_id)?
                };
                if let Some(slot) = slot {
                    let mut retargeted = Vec::new();
                    retarget(&out, blip.ok_or_else(unsupported)?, slot, &mut retargeted)?;
                    out = retargeted;
                }
                Ok(out)
            })?;
            (after, at)
        } else {
            let ObjectFrame::Append(anchor) = frame else {
                return Err(unsupported());
            };
            let host = Host::read(before, self.working.limits)?;
            blank::validate_shape(&self.working, persist, host.drawing)?;
            let next;
            (doc, next) = next_id(&doc, host.drawing)?;
            let bytes = frame_bytes(anchor, slot, object_id, next, false)?;
            (
                host.append(before, &bytes, 1, next)?,
                Position::new(shapes.len()),
            )
        };
        let update = Rewrite {
            owner: Owner::Slide(Position::new(index)),
            before: before.into(),
            after: after.into(),
        };
        if !changes.is_empty() {
            changes.push(Rewrite {
                owner: Owner::Document,
                before: self.working.document.bytes().into(),
                after: doc.into(),
            });
            self.live_document_changed = true;
        }
        if let Some(store) = store {
            self.publish_pages(changes)?;
            store.publish(self, &reader, update)?;
        } else {
            changes.push(update);
            self.publish_pages(changes)?;
        }
        if old.is_none() {
            self.set_slide_non_outline_data(slide, true)?;
        } else if preview.is_none() && matches!(old, Some((_, _, _, Some(_), false))) {
            self.attachment_notice = Some(
                "The slide still shows the previous file's preview. Supply preview to update it. An earlier save in this PPT can still contain the previous file. Save a fresh copy in PowerPoint before sharing.",
            );
        }
        Ok(Target::new(slide, at))
    }
}

/// PowerPoint keeps the object number in both pictureId and ExObjRefAtom.
pub(super) fn rebind(shape: &[u8], old: u32, new: u32) -> Result<Vec<u8>> {
    let mut found = false;
    let changed = filter(shape, &mut |r| match wire::record_type(r)? {
        0xf00b | 0xf121 | 0xf122 => {
            let mut opt = r.to_vec();
            for prop in opt[8..]
                .chunks_exact_mut(6)
                .take(usize::from(wire::record_instance(r)?))
            {
                if u16::from_le_bytes([prop[0], prop[1]]) == 0x10b
                    && read_payload_u32(prop, 2)? == old
                {
                    prop[2..].copy_from_slice(&new.to_le_bytes());
                }
            }
            Ok(Some(opt))
        },
        0xf011 => filter(r, &mut |atom| {
            if wire::record_type(atom)? != T::ExternalObjectRefAtom.as_u16() {
                return Ok(None);
            }
            if found || read_payload_u32(atom, 8)? != old || atom.len() != 12 {
                return Err(unsupported());
            }
            found = true;
            Ok(Some(wire::rebuild(atom, &new.to_le_bytes())?))
        }),
        _ => Ok(None),
    })?;
    changed.filter(|_| found).ok_or_else(unsupported)
}

pub(super) fn frame_bytes(
    anchor: crate::Anchor,
    slot: Option<u32>,
    object_id: u32,
    next: u32,
    media: bool,
) -> Result<Vec<u8>> {
    if anchor.width() <= 0
        || anchor.height() <= 0
        || [anchor.top(), anchor.left(), anchor.right(), anchor.bottom()]
            .into_iter()
            .any(|n| i16::try_from(n).is_err())
    {
        return Err(super::invalid(
            "use a positive object size within the compact PPT anchor",
        ));
    }
    let mut frame = ChartFrame::new(
        emu(anchor.left().into()),
        emu(anchor.top().into()),
        emu(anchor.width()),
        emu(anchor.height()),
        object_id,
    )
    .map_err(|_| unsupported())?;
    frame.ole = !media;
    frame.media = media;
    frame.preview = Some(PictureId::new(slot.ok_or_else(unsupported)?).map_err(|_| unsupported())?);
    let bytes = chart::build_chart_sp_container(&frame, next).map_err(|_| unsupported())?;
    Ok(bytes)
}
