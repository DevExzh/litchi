//! Mirror flags of a drawing.

use super::{Error, PackageError, Refusal, Replacement, Result, Transaction, missing_record};

impl Transaction {
    /// Set the requested mirror flags in the selected shape's OfficeArtFSP.
    pub(crate) fn set_shape_flip(
        &mut self,
        target: crate::text_edit::Target,
        members: &[usize],
        horizontal: Option<bool>,
        vertical: Option<bool>,
    ) -> Result<()> {
        let position = target.slide();
        self.require_position(position)?;
        let persist_id = self.document.slides()?[position.get()].persist_id();
        let source_position = self
            .working
            .document
            .slides()
            .iter()
            .position(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let presentation = self.working_presentation()?;
        let slide = presentation
            .slide_at(source_position)?
            .ok_or(Error::Refused(Refusal::SlideNotFound { position }))?;
        let shape = super::super::stacking::selected(&slide, target, members)?;
        if !members.is_empty() {
            super::super::stacking::check_preset(shape)?;
        }
        let placeholder = matches!(shape, crate::shapes::ShapeEnum::Placeholder(_));
        let supports_flip = match shape {
            crate::shapes::ShapeEnum::Picture(picture) => {
                picture.frame_kind() == crate::shapes::PictureFrameKind::Picture
            },
            crate::shapes::ShapeEnum::AutoShape(_)
            | crate::shapes::ShapeEnum::Group(_)
            | crate::shapes::ShapeEnum::Line(_)
            | crate::shapes::ShapeEnum::TextBox(_)
            | crate::shapes::ShapeEnum::Placeholder(_) => true,
            _ => false,
        };
        let shape_id = crate::text_edit::native_shape_id(shape);
        let attached = slide.is_attached_connector(shape_id)?;
        self.stage_records(Some(position), false, |view| {
            let original = view.slide.ok_or_else(missing_record)?.bytes;
            let updated =
                crate::hyperlink::edit::rewrite_slide_shape(original, shape_id, &mut |shape| {
                    set_fsp_flip(shape, horizontal, vertical, placeholder)
                })?;
            if attached && updated != original {
                let mut mirrored = false;
                crate::hyperlink::edit::rewrite_slide_shape(original, shape_id, &mut |shape| {
                    let changed = set_fsp_flip(shape, horizontal, None, placeholder)?;
                    mirrored = changed != shape;
                    Ok(changed)
                })?;
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: if mirrored { "flipH" } else { "flipV" },
                    reason: "a solver rule controls the connector endpoints",
                }));
            }
            if !supports_flip && updated != original {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "shape",
                    reason: "this frame does not support mirror edits",
                }));
            }
            Ok(Replacement {
                slide: (updated != original).then_some(updated),
                document: None,
            })
        })
        .map(drop)
    }
}

/// Patch only fFlipH and fFlipV in the single OfficeArtFSP ([MS-ODRAW] 2.2.40).
fn set_fsp_flip(
    shape: &[u8],
    horizontal: Option<bool>,
    vertical: Option<bool>,
    placeholder: bool,
) -> Result<Vec<u8>> {
    use crate::odraw::{Flags, RecordKind};
    use crate::record_wire as wire;

    let mut offset = wire::HEADER_LEN;
    let mut start = None;
    for child in wire::children(shape)? {
        let child = child?;
        if wire::record_type(child)? == RecordKind::Sp.raw() {
            if wire::record_version(child)? != 2 || child.len() != 16 || start.is_some() {
                return Err(PackageError::Corrupted(
                    "PPT shape has an invalid or duplicate OfficeArtFSP".into(),
                )
                .into());
            }
            start = Some(offset + 12);
        }
        offset += child.len();
    }
    let start = start
        .ok_or_else(|| PackageError::Corrupted("PPT shape is missing its OfficeArtFSP".into()))?;
    let mut output = shape.to_vec();
    let field: &mut [u8; 4] = (&mut output[start..start + 4])
        .try_into()
        .map_err(|_| missing_record())?;
    let mut flags = Flags::from_bits_retain(u32::from_le_bytes(*field));
    if let Some(value) = horizontal {
        if placeholder && value != flags.contains(Flags::FLIP_H) {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "placeholder",
                reason: "a horizontal mirror of a text placeholder is lost on import",
            }));
        }
        flags.set(Flags::FLIP_H, value);
    }
    if let Some(value) = vertical {
        flags.set(Flags::FLIP_V, value);
    }
    *field = flags.bits().to_le_bytes();
    wire::finish_drawing_edit(shape, &mut output, 0)?;
    Ok(output)
}
