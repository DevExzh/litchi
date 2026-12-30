//! Attach an embedded image to a new top-level OfficeArt picture frame.
use super::{FillStore, Owner, Result, Rewrite, Target, Transaction, missing};
use crate::{
    Anchor,
    package::edit::PictureSource,
    slide_order::{
        add_shape::{Host, next_id},
        blank,
    },
    writer::{ShapeKind, blip, escher},
};
use litchi_core::Position;
use litchi_core::unit::ppt_master_i64_to_emu_i32 as emu;
use litchi_odraw::image;
use std::borrow::Cow;

impl Transaction {
    pub(crate) fn append_picture(
        &mut self,
        slide: Position,
        anchor: Anchor,
        source: PictureSource,
    ) -> Result<Target> {
        if anchor.width() <= 0
            || anchor.height() <= 0
            || [anchor.left(), anchor.top(), anchor.right(), anchor.bottom()]
                .into_iter()
                .any(|n| i16::try_from(n).is_err())
        {
            return Err(super::invalid(
                "use a positive picture size within the compact PPT anchor",
            ));
        }
        let (reader, index) = self.located(slide)?;
        let persist = self.working.document.slides()[index].persist_id();
        let before = reader.record_bytes_in_snapshot(persist)?;
        let host = Host::read(before, self.working.limits)?;
        blank::validate_shape(&self.working, persist, host.drawing)?;
        let (document, id) = next_id(self.working.document.bytes(), host.drawing)?;
        let store = FillStore::for_frame(&reader, anchor, &source)?;
        let shape = escher::UserShapeData {
            shape_type: ShapeKind::PictureFrame.to_escher_type(),
            x: emu(i64::from(anchor.left())),
            y: emu(i64::from(anchor.top())),
            width: emu(anchor.width()),
            height: emu(anchor.height()),
            picture_index: Some(store.slots[0]),
            // PowerPoint drops filename-like descriptions on unnamed frames.
            name: Some(format!("Picture {id}")),
            ..Default::default()
        };
        let mut added = Vec::new();
        escher::append_user_shape_container(&mut added, id, &shape).map_err(|_| missing())?;
        let after = host.append(before, &added, 1, id)?;
        store.publish_with_document(
            self,
            &reader,
            Rewrite {
                owner: Owner::Slide(Position::new(index)),
                before: before.into(),
                after: after.into(),
            },
            Some(&document),
        )?;
        self.set_slide_non_outline_data(slide, true)?;
        blank::validate_shape(&self.working, persist, host.drawing)?;
        let reopened = self.working_presentation()?;
        let page = reopened.slide_at(index)?.ok_or_else(missing)?;
        let shapes = page.shapes()?;
        if shapes
            .last()
            .is_none_or(|s| s.id() != id || s.as_picture().is_none())
        {
            return Err(missing());
        }
        Ok(Target::new(slide, Position::new(shapes.len() - 1)))
    }
}

impl FillStore {
    pub(super) fn for_frame(
        reader: &crate::Presentation,
        anchor: Anchor,
        source: &PictureSource,
    ) -> Result<Self> {
        Ok(match source {
            PictureSource::File(bytes) => {
                let (kind, payload) =
                    blip::picture_payload(bytes).map_err(super::Error::Refused)?;
                let geometry = kind.is_meta().then(|| geometry(kind, bytes, anchor));
                FillStore::register_payloads(
                    reader,
                    &[Some((kind, Cow::Borrowed(payload)))],
                    geometry,
                )?
            },
            PictureSource::Stored(slot) => {
                reader.image(*slot)?.ok_or_else(missing)?;
                FillStore {
                    slots: vec![(*slot).into()],
                    ..Default::default()
                }
            },
        })
    }
}

/// Logical clipping bounds and physical size for a metafile BLIP. The
/// standalone WMF header is absent from the stored payload.
fn geometry(kind: image::Kind, data: &[u8], anchor: Anchor) -> (image::Rect, image::Point) {
    use image::{Kind, Point, Rect};
    let mut size = Point {
        x: emu(anchor.width()),
        y: emu(anchor.height()),
    };
    let bounds = match kind {
        Kind::Emf => {
            let word = |i| i32::from_le_bytes([data[i], data[i + 1], data[i + 2], data[i + 3]]);
            // EMR_HEADER.rclFrame counts hundredths of a millimetre.
            if let (Some(x), Some(y)) = (
                word(32)
                    .checked_sub(word(24))
                    .and_then(|v| v.checked_mul(360)),
                word(36)
                    .checked_sub(word(28))
                    .and_then(|v| v.checked_mul(360)),
            ) && x > 0
                && y > 0
            {
                size = Point { x, y };
            }
            Rect {
                left: word(8),
                top: word(12),
                right: word(16),
                bottom: word(20),
            }
        },
        Kind::Wmf if data.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a]) => {
            let word = |i| i32::from(i16::from_le_bytes([data[i], data[i + 1]]));
            let bounds = Rect {
                left: word(6),
                top: word(8),
                right: word(10),
                bottom: word(12),
            };
            // The placeable header defines the image's physical size before
            // any resizing on the slide. OfficeArt stores it in EMUs.
            let inch = i64::from(u16::from_le_bytes([data[14], data[15]]));
            let extent = |units: i32| {
                let n = (i64::from(units) * 914_400).checked_div(inch)?;
                i32::try_from(n).ok().filter(|&v| v > 0)
            };
            if let (Some(x), Some(y)) = (
                extent(bounds.right - bounds.left),
                extent(bounds.bottom - bounds.top),
            ) {
                size = Point { x, y };
            }
            bounds
        },
        _ => Rect::default(),
    };
    (bounds, size)
}
