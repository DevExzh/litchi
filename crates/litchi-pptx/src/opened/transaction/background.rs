//! Shared background edits of slide, master and layout parts.

use litchi_core::Position;
use litchi_opc::{BlobPart, PackURI, constants::content_type as ct};

use super::{
    Edit, available_transfer_name, conformance_image_relationship, conformance_namespaces, invalid,
    transfer_reservations,
};
use crate::backgrounds::{BackgroundColor, GradientType, PictureStyle, SlideBackground};
use crate::{Error, Result, media_parts::Conformance};

/// Assign a direct slide background or adjust the current fill.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct BackgroundEdit {
    /// A new background. Leave absent to modify the current fill.
    pub paint: Option<SlideBackground>,
    /// Keep the linear gradient angle independent of the slide aspect ratio.
    pub unscaled: bool,
    /// Image placement, stretch or tile.
    pub mode: Option<PictureStyle>,
    /// Tile scale on both axes in percent, from 1 through 500.
    pub scale: Option<u16>,
    /// Opacity of a solid color or picture in thousandths of a percent.
    pub alpha: Option<u32>,
}

impl BackgroundEdit {
    /// Whether any fill attribute is assigned.
    #[must_use]
    pub fn adjusts_fill(&self) -> bool {
        self.mode.is_some() || self.scale.is_some() || self.alpha.is_some()
    }
}

impl Edit {
    /// Set the direct background of the selected slides. A picture shares
    /// one embedded part across all targets. Use [`SlideBackground::None`]
    /// to inherit from the layout again.
    ///
    /// # Errors
    /// Refuses missing slides, ambiguous background markup, unsupported
    /// fills or images, and output beyond the configured limits.
    pub fn set_slide_backgrounds(
        &mut self,
        slides: &[Position],
        change: &BackgroundEdit,
    ) -> Result<bool> {
        let mut parts = Vec::new();
        parts
            .try_reserve_exact(slides.len())
            .map_err(|source| Error::Allocation {
                resource: "slide backgrounds",
                source,
            })?;
        for &slide in slides {
            parts.push(self.resolve_slide(slide.into())?.part_name);
        }
        self.background(&parts, ct::PML_SLIDE, change)
    }

    /// Set the direct background of a master, or one of its layouts.
    ///
    /// # Errors
    /// As for [`Self::set_slide_backgrounds`], including a missing master or layout.
    pub fn set_master_background(
        &mut self,
        master: Position,
        layout: Option<Position>,
        change: &BackgroundEdit,
    ) -> Result<bool> {
        self.ensure_ready()?;
        let (part, ty) = match layout {
            None => (self.master_part(master)?, ct::PML_SLIDE_MASTER),
            Some(layout) => (self.layout_part(master, layout)?, ct::PML_SLIDE_LAYOUT),
        };
        self.background(&[part], ty, change)
    }

    fn background(&mut self, parts: &[PackURI], ty: &str, change: &BackgroundEdit) -> Result<bool> {
        if change.unscaled && !matches!(change.paint, Some(SlideBackground::Gradient { .. })) {
            return Err(invalid("unscaled angles require a gradient"));
        }
        if change.paint.is_none() && !change.adjusts_fill() {
            return Ok(false);
        }
        if change.alpha.is_some_and(|a| a > 100_000)
            || change.scale.is_some_and(|s| !(1..=500).contains(&s))
        {
            return Err(invalid("invalid background opacity or tile scale"));
        }
        let value = change.paint.as_ref().unwrap_or(&SlideBackground::None);
        let supported = |color: &BackgroundColor| {
            matches!(color, BackgroundColor::Scheme(s) if *s != litchi_drawingml::color::Scheme::Placeholder)
                || matches!(color, BackgroundColor::Rgb(rgb) if rgb.alpha().is_none())
        };
        match value {
            SlideBackground::None
            | SlideBackground::Picture {
                style: PictureStyle::Stretch | PictureStyle::Tile,
                ..
            } => {},
            SlideBackground::Solid { color } if supported(color) => {},
            SlideBackground::Gradient {
                gradient_type: GradientType::Linear,
                angle: Some(angle),
                stops,
            } if angle.fract() == 0.0
                && (0.0..360.0).contains(angle)
                && (2..=256).contains(&stops.len())
                && stops.iter().all(|stop| supported(stop.color())) => {},
            _ => {
                return Err(invalid(
                    "expected a solid color, linear gradient, picture or inherited background",
                ));
            },
        }
        let limit = self.semantic_limits().shape().output_bytes();
        let mut candidate = self.working.clone();
        let image = if let Some((data, format)) = value.image_data() {
            let maximum = self.source_ref()?.limits.max_patch_bytes();
            if data.len() > maximum {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::PatchBytes,
                    observed: data.len(),
                    maximum,
                });
            }
            if crate::ImageFormat::detect_from_bytes(data).as_ref() != Some(format) {
                return Err(invalid("invalid background image format"));
            }
            let mut existing = None;
            for part in self.working.iter_parts() {
                if part.content_type() == format.mime_type()
                    && part.partname().as_str().starts_with("/ppt/media/")
                    && part.payload_len()? == data.len()
                    && self.working.get_part(part.partname())?.blob() == data
                {
                    existing = Some(part.partname().clone());
                    break;
                }
            }
            let name = if let Some(name) = existing {
                name
            } else {
                let preferred = PackURI::new(format!("/ppt/media/image1.{}", format.extension()))?;
                let name = available_transfer_name(&preferred, &transfer_reservations(&candidate))?;
                candidate.try_add_part(Box::new(BlobPart::new(
                    name.clone(),
                    format.mime_type().to_owned(),
                    data.to_vec(),
                )))?;
                name
            };
            Some(name)
        } else {
            None
        };
        let mut changed = false;
        let mut removed = Vec::new();
        for part in parts {
            let owner = candidate.get_part_mut(part)?;
            crate::parts::validate_content_type(owner, ty)?;
            let conformance = if super::super::insert::strict(owner.blob())? {
                Conformance::Strict
            } else {
                Conformance::Transitional
            };
            let rid = image.as_ref().map(|name| {
                owner.relate_to(
                    &name.relative_ref(part.base_uri()),
                    conformance_image_relationship(conformance),
                )
            });
            let (p, a, r) = conformance_namespaces(conformance);
            let fill = value.background_fill(
                rid.as_deref(),
                conformance == Conformance::Strict,
                change.unscaled,
            )?;
            let next = super::super::text_format::background::replace(
                owner.blob(),
                &fill,
                change,
                (p, a, r),
                limit,
            )?;
            if next != owner.blob() {
                // Retire only image references removed by this splice. An
                // image may also be in a shape, or on a different slide.
                if change.paint.is_some()
                    && memchr::memmem::find(owner.blob(), b"blipFill").is_some()
                {
                    use litchi_opc::constants::relationship_type::{IMAGE, STRICT_IMAGE};
                    let before = super::shape_relationship_ids(owner.blob(), owner.rels())?;
                    let after = super::shape_relationship_ids(&next, owner.rels())?;
                    for id in before.difference(&after) {
                        if owner
                            .rels()
                            .get(id)
                            .is_some_and(|r| matches!(r.reltype(), IMAGE | STRICT_IMAGE))
                            && let Some(rel) = owner.rels_mut().remove(id)
                            && !rel.is_external()
                        {
                            removed.push(rel.target_partname()?);
                        }
                    }
                }
                owner.set_blob(next);
                changed = true;
            }
        }
        if changed {
            super::remove_unreferenced_dependencies(&mut candidate, removed)?;
            self.working = candidate;
        }
        Ok(changed)
    }
}

#[test]
fn empty_background_edit_keeps_the_master_fill() -> Result<()> {
    let package = crate::Package::new()?;
    let mut edit = package.edit()?;
    let paint = SlideBackground::solid(BackgroundColor::srgb("123456").unwrap());
    let set = BackgroundEdit {
        paint: Some(paint),
        ..Default::default()
    };
    let first = Position::new(0);
    edit.set_master_background(first, None, &set)?;
    assert!(!edit.set_master_background(first, None, &BackgroundEdit::default())?);
    let clear = BackgroundEdit {
        paint: Some(SlideBackground::None),
        ..Default::default()
    };
    assert!(edit.set_master_background(first, None, &clear)?);
    Ok(())
}
