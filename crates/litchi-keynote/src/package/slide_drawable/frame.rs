//! Set the frame of a slide drawable by its source identity.

use super::{
    DrawableSelector, Edit, Error, Geometry, Kind, Operation, Refusal, SlideSelector, Unsupported,
    inventory,
};

impl Edit<'_> {
    /// Stage a new frame for one drawable.
    ///
    /// The frame is in parent coordinates. A geometry without a rotation
    /// keeps the current angle. Audio controls can be moved with their
    /// original zero size. Changing a table extent also sizes its grid.
    /// Setting the current frame stages nothing.
    ///
    /// # Errors
    ///
    /// Returns typed selector errors, [`Refusal::InvalidGeometry`], and
    /// [`Refusal::Unsupported`] for other kinds.
    ///
    /// ```no_run
    /// use litchi_keynote::slide::drawable::Geometry;
    /// use litchi_keynote::{DrawableSelector, Package, SlideSelector};
    ///
    /// # fn main() -> Result<(), Box<dyn std::error::Error>> {
    /// let package = Package::open("deck.key")?;
    /// let mut edit = package.edit_slide_drawables();
    /// edit.set_geometry(
    ///     SlideSelector::index(0),
    ///     DrawableSelector::index(1),
    ///     Geometry::new(10.0, 20.0, 300.0, 200.0).with_rotation(90.0),
    /// )?;
    /// let _commit = edit.commit()?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn set_geometry<'s>(
        &mut self,
        slide: impl Into<SlideSelector<'s>>,
        drawable: impl Into<DrawableSelector>,
        geometry: Geometry,
    ) -> Result<&mut Self, Error> {
        let (selected, item) = self.drawable(slide.into(), drawable.into())?;
        let unsupported = || {
            Error::Refused(Refusal::Unsupported {
                reason: Unsupported::Kind { kind: item.kind },
            })
        };
        let original = item.geometry.ok_or_else(unsupported)?;
        if item.kind == Kind::Other || item.message_type == inventory::CONNECTION_LINE {
            return Err(unsupported());
        }
        let valid = match item.kind {
            Kind::Audio => {
                if (geometry.width, geometry.height) != (original.width, original.height)
                    || geometry
                        .rotation
                        .is_some_and(|angle| Some(angle) != original.rotation)
                {
                    return Err(unsupported());
                }
                geometry.x.is_finite() && geometry.y.is_finite()
            },
            Kind::Line if geometry.height == 0.0 && original.height == 0.0 => {
                geometry.x.is_finite()
                    && geometry.y.is_finite()
                    && geometry.width.is_finite()
                    && geometry.width > 0.0
                    && geometry.rotation.is_none_or(f32::is_finite)
            },
            _ => geometry.is_valid(),
        };
        if !valid {
            return Err(Error::Refused(Refusal::InvalidGeometry));
        }
        let earlier = self
            .operations
            .iter()
            .rev()
            .find_map(|operation| match operation {
                Operation::Geometry {
                    drawable, geometry, ..
                } if *drawable == item.identifier => Some(*geometry),
                _ => None,
            });
        let current = earlier.or(item.geometry);
        let geometry = Geometry {
            rotation: geometry
                .rotation
                .or(current.and_then(|current| current.rotation)),
            ..geometry
        };
        if earlier.is_none() && item.geometry == Some(geometry) {
            // Already in place: staging nothing keeps the patch a no-op.
            return Ok(self);
        }
        let grid = if item.kind == Kind::Table
            && current.is_some_and(|g| (g.width, g.height) != (geometry.width, geometry.height))
        {
            Some(Box::new(self.grid(item.identifier)?))
        } else {
            None
        };
        self.operations.push(Operation::Geometry {
            grid,
            line: item.kind == Kind::Line,
            slide: selected.identifier,
            drawable: item.identifier,
            message_index: item.message_index,
            message_type: item.message_type,
            geometry,
        });
        Ok(self)
    }
}

/// A native straight line carries its length in the Bézier path source too.
pub(super) fn resize_line(payload: &[u8], geometry: Geometry) -> Result<Option<Vec<u8>>, Error> {
    use litchi_iwa_codecs::drawable::shape_style as codec;
    let limits = codec::Limits::DEFAULT;
    if let Some(stored) = codec::line(payload, limits).map_err(|_| Error::InvalidSource)? {
        let target = codec::Geometry {
            position: Some([geometry.x, geometry.y]),
            size: Some([geometry.width, geometry.height]),
            angle: geometry.rotation,
            flags: None,
        };
        let width = if stored
            .geometry
            .size
            .is_some_and(|[w, _]| w == geometry.width)
        {
            stored.natural_width
        } else {
            geometry.width
        };
        let data = codec::rewrite_line(payload, target, width, limits)
            .map_err(|_| Error::InvalidSource)?
            .into_bytes()
            .into_owned();

        return Ok(Some(data));
    }
    Ok(None)
}
