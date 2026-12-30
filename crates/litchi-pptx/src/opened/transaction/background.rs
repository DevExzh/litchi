//! Shared background edits of slide, master and layout parts.

use litchi_core::Position;
use litchi_opc::{PackURI, constants::content_type as ct};

use super::{Edit, conformance_image_relationship, conformance_namespaces, invalid};
use crate::backgrounds::{BackgroundColor, GradientType, PictureStyle, SlideBackground};
use crate::{Error, Result, media_parts::Conformance};

/// Assign a direct slide background or adjust the current fill.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct BackgroundEdit {
    /// A new background. Leave absent to modify the current fill.
    pub paint: Option<SlideBackground>,
    /// Native SVG source when the picture in `paint` supplies its raster fallback.
    pub svg: Option<Vec<u8>>,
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
            Some(super::picture_fill::embed_image(
                &mut candidate,
                data,
                Some(format),
            )?)
        } else {
            None
        };
        let svg = if let Some(data) = &change.svg {
            if image.is_none() {
                return Err(invalid("an SVG background requires a picture fallback"));
            }
            let maximum = self.source_ref()?.limits.max_patch_bytes();
            if data.len() > maximum {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::PatchBytes,
                    observed: data.len(),
                    maximum,
                });
            }
            Some(super::picture_fill::embed_image(
                &mut candidate,
                data,
                None,
            )?)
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
            let mut relate = |name: &PackURI| {
                owner.relate_to(
                    &name.relative_ref(part.base_uri()),
                    conformance_image_relationship(conformance),
                )
            };
            let rid = image.as_ref().map(&mut relate);
            let vector = svg.as_ref().map(relate);
            let (p, a, r) = conformance_namespaces(conformance);
            let fill = value.background_fill(
                rid.as_deref(),
                vector.as_deref(),
                conformance == Conformance::Strict,
                change.unscaled,
            )?;
            let next = super::super::text_format::background::replace(
                owner.blob(),
                &fill,
                vector.as_deref(),
                change,
                (p, a, r),
                limit,
            )?;
            if next != owner.blob() || vector.is_some() {
                // Retire only image references removed by this splice. An
                // image may also be in a shape, or on a different slide.
                if change.paint.is_some()
                    && memchr::memmem::find(owner.blob(), b"blipFill").is_some()
                {
                    let before = owner.blob_arc();
                    removed.extend(super::picture_fill::retire_images(
                        owner,
                        &before,
                        &next,
                        &mut rid.into_iter(),
                    )?);
                }
                if next != owner.blob() {
                    owner.set_blob(next);
                    changed = true;
                }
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
