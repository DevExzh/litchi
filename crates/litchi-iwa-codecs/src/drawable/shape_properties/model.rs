/// Neutral finite drawable point.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Point {
    pub(super) x: f32,
    pub(super) y: f32,
}

impl Point {
    /// Construct a point. Finiteness is checked when a write is prepared.
    #[must_use]
    pub const fn new(x: f32, y: f32) -> Self {
        Self { x, y }
    }

    /// Horizontal coordinate.
    #[must_use]
    pub const fn x(self) -> f32 {
        self.x
    }

    /// Vertical coordinate.
    #[must_use]
    pub const fn y(self) -> f32 {
        self.y
    }
}

/// Neutral drawable size in document points.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Size {
    pub(super) width: f32,
    pub(super) height: f32,
}

impl Size {
    /// Construct a size. Finiteness and non-negativity are checked when a
    /// write is prepared.
    #[must_use]
    pub const fn new(width: f32, height: f32) -> Self {
        Self { width, height }
    }

    /// Width.
    #[must_use]
    pub const fn width(self) -> f32 {
        self.width
    }

    /// Height.
    #[must_use]
    pub const fn height(self) -> f32 {
        self.height
    }
}

/// Optional geometry carried by one drawable.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GeometrySnapshot {
    pub(super) position: Option<Point>,
    pub(super) size: Option<Size>,
    pub(super) flags: Option<u32>,
    pub(super) angle: Option<f32>,
}

impl GeometrySnapshot {
    /// Position, preserving field presence.
    #[must_use]
    pub const fn position(self) -> Option<Point> {
        self.position
    }

    /// Size, preserving field presence.
    #[must_use]
    pub const fn size(self) -> Option<Size> {
        self.size
    }

    /// Native reflection/transform flags.
    #[must_use]
    pub const fn flags(self) -> Option<u32> {
        self.flags
    }

    /// Native rotation in degrees.
    #[must_use]
    pub const fn angle(self) -> Option<f32> {
        self.angle
    }
}

/// Borrowed shared properties of one drawable.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DrawablePropertiesSnapshot<'source> {
    pub(super) hyperlink_url: Option<&'source str>,
    pub(super) locked: Option<bool>,
    pub(super) aspect_ratio_locked: Option<bool>,
    pub(super) accessibility_description: Option<&'source str>,
}

impl<'source> DrawablePropertiesSnapshot<'source> {
    /// Explicit hyperlink URL, if present.
    #[must_use]
    pub const fn hyperlink_url(self) -> Option<&'source str> {
        self.hyperlink_url
    }

    /// Explicit lock state, if present.
    #[must_use]
    pub const fn locked(self) -> Option<bool> {
        self.locked
    }

    /// Explicit aspect-ratio lock state, if present.
    #[must_use]
    pub const fn aspect_ratio_locked(self) -> Option<bool> {
        self.aspect_ratio_locked
    }

    /// Explicit accessibility description, if present.
    #[must_use]
    pub const fn accessibility_description(self) -> Option<&'source str> {
        self.accessibility_description
    }
}

/// Semantic projection of one direct drawable archive.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct DrawableSnapshot<'source> {
    pub(super) geometry: Option<GeometrySnapshot>,
    pub(super) properties: DrawablePropertiesSnapshot<'source>,
}

impl<'source> DrawableSnapshot<'source> {
    /// Return the optional geometry envelope.
    #[must_use]
    pub const fn geometry(self) -> Option<GeometrySnapshot> {
        self.geometry
    }

    /// Return the shared drawable properties.
    #[must_use]
    pub const fn properties(self) -> DrawablePropertiesSnapshot<'source> {
        self.properties
    }
}

/// One source-preserving optional-field update.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FieldUpdate<T> {
    /// Retain the complete source field span.
    Preserve,
    /// Replace or append the canonical field.
    Set(T),
    /// Remove the canonical field if present.
    Clear,
}

impl<T> FieldUpdate<T> {
    /// Preserve the source field.
    #[must_use]
    pub const fn preserve() -> Self {
        Self::Preserve
    }

    /// Set a value.
    #[must_use]
    pub const fn set(value: T) -> Self {
        Self::Set(value)
    }

    /// Clear a field.
    #[must_use]
    pub const fn clear() -> Self {
        Self::Clear
    }
}

/// Requested geometry changes. The default preserves every source field.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GeometryWrite {
    pub(super) position: FieldUpdate<Point>,
    pub(super) size: FieldUpdate<Size>,
    pub(super) flags: FieldUpdate<u32>,
    pub(super) angle: FieldUpdate<f32>,
    pub(super) remove_envelope: bool,
}

impl Default for GeometryWrite {
    fn default() -> Self {
        Self::preserve()
    }
}

impl GeometryWrite {
    /// Preserve every geometry field.
    #[must_use]
    pub const fn preserve() -> Self {
        Self {
            position: FieldUpdate::Preserve,
            size: FieldUpdate::Preserve,
            flags: FieldUpdate::Preserve,
            angle: FieldUpdate::Preserve,
            remove_envelope: false,
        }
    }

    /// Remove the outer geometry envelope without adding any canonical field.
    ///
    /// This is useful when a semantic edit must restore a source that had no
    /// `GeometryArchive` field. Unknown fields in the envelope are removed as
    /// part of the envelope; callers should use this only when the target
    /// source state proves that the envelope was absent.
    #[must_use]
    pub const fn remove_envelope(mut self) -> Self {
        self.remove_envelope = true;
        self
    }

    /// Construct an exact replacement. `None` clears each selected field.
    #[must_use]
    pub fn new(
        position: Option<Point>,
        size: Option<Size>,
        flags: Option<u32>,
        angle: Option<f32>,
    ) -> Self {
        Self::preserve()
            .with_position(position)
            .with_size(size)
            .with_flags(flags)
            .with_angle(angle)
    }

    /// Construct a replacement from an optional existing geometry envelope.
    #[must_use]
    pub fn from_snapshot(snapshot: Option<GeometrySnapshot>) -> Self {
        match snapshot {
            Some(snapshot) => Self::new(
                snapshot.position,
                snapshot.size,
                snapshot.flags,
                snapshot.angle,
            ),
            None => Self::new(None, None, None, None),
        }
    }

    /// Set or clear position.
    #[must_use]
    pub fn with_position(mut self, value: Option<Point>) -> Self {
        self.position = option_update(value);
        self
    }

    /// Set or clear size.
    #[must_use]
    pub fn with_size(mut self, value: Option<Size>) -> Self {
        self.size = option_update(value);
        self
    }

    /// Set or clear flags.
    #[must_use]
    pub fn with_flags(mut self, value: Option<u32>) -> Self {
        self.flags = option_update(value);
        self
    }

    /// Set or clear angle.
    #[must_use]
    pub fn with_angle(mut self, value: Option<f32>) -> Self {
        self.angle = option_update(value);
        self
    }

    /// Set an explicit position.
    #[must_use]
    pub const fn set_position(mut self, value: Point) -> Self {
        self.position = FieldUpdate::Set(value);
        self
    }

    /// Clear position.
    #[must_use]
    pub const fn clear_position(mut self) -> Self {
        self.position = FieldUpdate::Clear;
        self
    }

    /// Set an explicit size.
    #[must_use]
    pub const fn set_size(mut self, value: Size) -> Self {
        self.size = FieldUpdate::Set(value);
        self
    }

    /// Clear size.
    #[must_use]
    pub const fn clear_size(mut self) -> Self {
        self.size = FieldUpdate::Clear;
        self
    }

    /// Set explicit flags.
    #[must_use]
    pub const fn set_flags(mut self, value: u32) -> Self {
        self.flags = FieldUpdate::Set(value);
        self
    }

    /// Clear flags.
    #[must_use]
    pub const fn clear_flags(mut self) -> Self {
        self.flags = FieldUpdate::Clear;
        self
    }

    /// Set explicit rotation.
    #[must_use]
    pub const fn set_angle(mut self, value: f32) -> Self {
        self.angle = FieldUpdate::Set(value);
        self
    }

    /// Clear rotation.
    #[must_use]
    pub const fn clear_angle(mut self) -> Self {
        self.angle = FieldUpdate::Clear;
        self
    }
}

/// Requested shared drawable-property changes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DrawablePropertiesWrite<'value> {
    pub(super) hyperlink_url: FieldUpdate<&'value str>,
    pub(super) locked: FieldUpdate<bool>,
    pub(super) aspect_ratio_locked: FieldUpdate<bool>,
    pub(super) accessibility_description: FieldUpdate<&'value str>,
}

impl<'value> DrawablePropertiesWrite<'value> {
    /// Preserve every source property.
    #[must_use]
    pub const fn preserve() -> Self {
        Self {
            hyperlink_url: FieldUpdate::Preserve,
            locked: FieldUpdate::Preserve,
            aspect_ratio_locked: FieldUpdate::Preserve,
            accessibility_description: FieldUpdate::Preserve,
        }
    }

    /// Construct an exact replacement. `None` clears a property.
    #[must_use]
    pub fn new(
        hyperlink_url: Option<&'value str>,
        locked: Option<bool>,
        aspect_ratio_locked: Option<bool>,
        accessibility_description: Option<&'value str>,
    ) -> Self {
        Self::preserve()
            .with_hyperlink_url(hyperlink_url)
            .with_locked(locked)
            .with_aspect_ratio_locked(aspect_ratio_locked)
            .with_accessibility_description(accessibility_description)
    }

    /// Construct an exact replacement from a borrowed snapshot.
    #[must_use]
    pub fn from_snapshot(snapshot: DrawablePropertiesSnapshot<'value>) -> Self {
        Self::new(
            snapshot.hyperlink_url,
            snapshot.locked,
            snapshot.aspect_ratio_locked,
            snapshot.accessibility_description,
        )
    }

    /// Set or clear the hyperlink.
    #[must_use]
    pub fn with_hyperlink_url(mut self, value: Option<&'value str>) -> Self {
        self.hyperlink_url = option_update(value);
        self
    }

    /// Alias using the shorter native property name.
    #[must_use]
    pub fn with_hyperlink(self, value: Option<&'value str>) -> Self {
        self.with_hyperlink_url(value)
    }

    /// Set or clear lock state.
    #[must_use]
    pub fn with_locked(mut self, value: Option<bool>) -> Self {
        self.locked = option_update(value);
        self
    }

    /// Set or clear aspect-ratio lock state.
    #[must_use]
    pub fn with_aspect_ratio_locked(mut self, value: Option<bool>) -> Self {
        self.aspect_ratio_locked = option_update(value);
        self
    }

    /// Set or clear accessibility text.
    #[must_use]
    pub fn with_accessibility_description(mut self, value: Option<&'value str>) -> Self {
        self.accessibility_description = option_update(value);
        self
    }

    /// Set an explicit hyperlink.
    #[must_use]
    pub const fn set_hyperlink_url(mut self, value: &'value str) -> Self {
        self.hyperlink_url = FieldUpdate::Set(value);
        self
    }

    /// Alias using the shorter native property name.
    #[must_use]
    pub const fn set_hyperlink(self, value: &'value str) -> Self {
        self.set_hyperlink_url(value)
    }

    /// Clear the hyperlink.
    #[must_use]
    pub const fn clear_hyperlink_url(mut self) -> Self {
        self.hyperlink_url = FieldUpdate::Clear;
        self
    }

    /// Set an explicit lock state.
    #[must_use]
    pub const fn set_locked(mut self, value: bool) -> Self {
        self.locked = FieldUpdate::Set(value);
        self
    }

    /// Clear lock state.
    #[must_use]
    pub const fn clear_locked(mut self) -> Self {
        self.locked = FieldUpdate::Clear;
        self
    }

    /// Set an explicit aspect-ratio lock state.
    #[must_use]
    pub const fn set_aspect_ratio_locked(mut self, value: bool) -> Self {
        self.aspect_ratio_locked = FieldUpdate::Set(value);
        self
    }

    /// Clear aspect-ratio lock state.
    #[must_use]
    pub const fn clear_aspect_ratio_locked(mut self) -> Self {
        self.aspect_ratio_locked = FieldUpdate::Clear;
        self
    }

    /// Set an explicit accessibility description.
    #[must_use]
    pub const fn set_accessibility_description(mut self, value: &'value str) -> Self {
        self.accessibility_description = FieldUpdate::Set(value);
        self
    }

    /// Clear accessibility text.
    #[must_use]
    pub const fn clear_accessibility_description(mut self) -> Self {
        self.accessibility_description = FieldUpdate::Clear;
        self
    }
}

fn option_update<T>(value: Option<T>) -> FieldUpdate<T> {
    match value {
        Some(value) => FieldUpdate::Set(value),
        None => FieldUpdate::Clear,
    }
}
