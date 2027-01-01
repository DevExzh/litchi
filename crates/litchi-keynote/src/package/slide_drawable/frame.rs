//! Set the frame of a slide drawable by its source identity.

use super::{
    DrawableSelector, Edit, Error, Geometry, Operation, Refusal, SlideSelector, Unsupported,
};

impl Edit<'_> {
    /// Stage a new frame for one drawable.
    ///
    /// Text boxes, shapes, images and placeholders are supported; the shape
    /// path is left unchanged (Keynote scales it to the frame), as the host's
    /// `set_shape_geometry` does. A geometry without a rotation keeps the
    /// drawable's current rotation. Setting the current frame stages nothing.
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
        if !geometry.is_valid() {
            return Err(Error::Refused(Refusal::InvalidGeometry));
        }
        let (selected, item) = self.drawable(slide.into(), drawable.into())?;
        if !item.kind.geometry_editable() || item.geometry.is_none() {
            return Err(Error::Refused(Refusal::Unsupported {
                reason: Unsupported::Kind { kind: item.kind },
            }));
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
        self.operations.push(Operation::Geometry {
            slide: selected.identifier,
            drawable: item.identifier,
            message_index: item.message_index,
            message_type: item.message_type,
            geometry,
        });
        Ok(self)
    }
}
