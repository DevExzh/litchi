use super::{SpanIndex, fmt};

/// A finite manual endpoint of a value-axis range.
#[derive(Debug, Clone, Copy, PartialEq, PartialOrd)]
pub struct AxisValueBound(pub(super) f64);

impl AxisValueBound {
    /// Build a finite endpoint.
    pub fn new(value: f64) -> Result<Self, ValueAxisSemanticError> {
        if value.is_finite() {
            Ok(Self(value))
        } else {
            Err(ValueAxisSemanticError::NonFiniteBound)
        }
    }

    /// Return the endpoint value.
    #[must_use]
    pub const fn value(self) -> f64 {
        self.0
    }
}

impl TryFrom<f64> for AxisValueBound {
    type Error = ValueAxisSemanticError;

    fn try_from(value: f64) -> Result<Self, Self::Error> {
        Self::new(value)
    }
}

/// Optional manual endpoints for a value axis.
#[derive(Debug, Clone, Copy)]
pub struct AxisValueBounds {
    pub(super) minimum: Option<AxisValueBound>,
    pub(super) maximum: Option<AxisValueBound>,
}

impl AxisValueBounds {
    /// Build optional endpoints, rejecting non-finite and inverted ranges.
    pub fn new(
        minimum: Option<AxisValueBound>,
        maximum: Option<AxisValueBound>,
    ) -> Result<Self, ValueAxisSemanticError> {
        if let (Some(minimum), Some(maximum)) = (minimum, maximum)
            && minimum.value() > maximum.value()
        {
            return Err(ValueAxisSemanticError::InvertedBounds);
        }
        Ok(Self { minimum, maximum })
    }

    /// Automatic lower and upper bounds.
    #[must_use]
    pub const fn automatic() -> Self {
        Self {
            minimum: None,
            maximum: None,
        }
    }

    /// Build a fully manual range.
    pub fn fixed(
        minimum: AxisValueBound,
        maximum: AxisValueBound,
    ) -> Result<Self, ValueAxisSemanticError> {
        Self::new(Some(minimum), Some(maximum))
    }

    /// Return the optional lower endpoint.
    #[must_use]
    pub const fn minimum(self) -> Option<AxisValueBound> {
        self.minimum
    }

    /// Return the optional upper endpoint.
    #[must_use]
    pub const fn maximum(self) -> Option<AxisValueBound> {
        self.maximum
    }
}

impl PartialEq for AxisValueBounds {
    // Bounds are compared by their semantic numeric values. In particular,
    // IEEE-754 positive and negative zero are equal here, so a rewrite that
    // only changes a zero's sign preserves the original fixed64 source span.
    fn eq(&self, other: &Self) -> bool {
        self.minimum.map(AxisValueBound::value) == other.minimum.map(AxisValueBound::value)
            && self.maximum.map(AxisValueBound::value) == other.maximum.map(AxisValueBound::value)
    }
}

/// A positive major-step count and non-negative minor-step count.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct AxisValueSteps {
    pub(super) major: Option<u32>,
    pub(super) minor: Option<u32>,
}

impl AxisValueSteps {
    /// Build optional native step counts.
    pub fn new(major: Option<u32>, minor: Option<u32>) -> Result<Self, ValueAxisSemanticError> {
        if major.is_some_and(|value| value == 0) {
            return Err(ValueAxisSemanticError::MajorStepsZero);
        }
        if major.is_some_and(|value| value > i32::MAX as u32) {
            return Err(ValueAxisSemanticError::MajorStepsOutOfRange);
        }
        if minor.is_some_and(|value| value > i32::MAX as u32) {
            return Err(ValueAxisSemanticError::MinorStepsOutOfRange);
        }
        Ok(Self { major, minor })
    }

    /// Automatic major and minor steps.
    #[must_use]
    pub const fn automatic() -> Self {
        Self {
            major: None,
            minor: None,
        }
    }

    /// Return the optional major-step count.
    #[must_use]
    pub const fn major(self) -> Option<u32> {
        self.major
    }

    /// Return the optional minor-step count.
    #[must_use]
    pub const fn minor(self) -> Option<u32> {
        self.minor
    }
}

/// Native value-axis scale, retaining future enum values.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum Scale {
    /// Linear value-axis scale.
    #[default]
    Linear,
    /// Logarithmic value-axis scale.
    Logarithmic,
    /// A future or otherwise unrecognized native integer.
    Unsupported(i32),
}

impl Scale {
    /// Decode the native signed enum integer.
    #[must_use]
    pub const fn from_native(value: i32) -> Self {
        match value {
            1 => Self::Linear,
            2 => Self::Logarithmic,
            other => Self::Unsupported(other),
        }
    }

    /// Return the native signed enum integer.
    #[must_use]
    pub const fn native_value(self) -> i32 {
        match self {
            Self::Linear => 1,
            Self::Logarithmic => 2,
            Self::Unsupported(value) => value,
        }
    }
}

/// Semantic construction failures for this projection's value types.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ValueAxisSemanticError {
    /// A bound was NaN or infinite.
    NonFiniteBound,
    /// Minimum is greater than maximum.
    InvertedBounds,
    /// Major steps must be positive.
    MajorStepsZero,
    /// Major steps do not fit the native signed field.
    MajorStepsOutOfRange,
    /// Minor steps do not fit the native signed field.
    MinorStepsOutOfRange,
}

impl fmt::Display for ValueAxisSemanticError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(match self {
            Self::NonFiniteBound => "chart value-axis bound must be finite",
            Self::InvertedBounds => "chart value-axis minimum exceeds maximum",
            Self::MajorStepsZero => "chart value-axis major step count must be positive",
            Self::MajorStepsOutOfRange => {
                "chart value-axis major step count exceeds the native signed range"
            },
            Self::MinorStepsOutOfRange => {
                "chart value-axis minor step count exceeds the native signed range"
            },
        })
    }
}

impl std::error::Error for ValueAxisSemanticError {}

/// The semantic value-axis settings represented by one generated extension.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct AxisValueSettings {
    pub(super) bounds: AxisValueBounds,
    pub(super) steps: AxisValueSteps,
    pub(super) scale: Scale,
}

impl AxisValueSettings {
    /// Build settings from validated semantic components.
    #[must_use]
    pub const fn new(bounds: AxisValueBounds, steps: AxisValueSteps, scale: Scale) -> Self {
        Self {
            bounds,
            steps,
            scale,
        }
    }

    /// Automatic/default settings.
    #[must_use]
    pub const fn automatic() -> Self {
        Self::new(
            AxisValueBounds::automatic(),
            AxisValueSteps::automatic(),
            Scale::Linear,
        )
    }

    /// Return bounds.
    #[must_use]
    pub const fn bounds(self) -> AxisValueBounds {
        self.bounds
    }

    /// Return step settings.
    #[must_use]
    pub const fn steps(self) -> AxisValueSteps {
        self.steps
    }

    /// Return scale, with absent native scale mapped to linear by snapshots.
    #[must_use]
    pub const fn scale(self) -> Scale {
        self.scale
    }
}

/// Borrowed semantic facts from one generated chart-axis extension.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct AxisValueSettingsSnapshot<'source> {
    pub(super) settings: AxisValueSettings,
    pub(super) decades: Option<i32>,
    pub(super) scale_present: bool,
    pub(super) raw: &'source [u8],
    pub(super) index: SpanIndex,
}

impl<'source> AxisValueSettingsSnapshot<'source> {
    /// Return the aggregate semantic settings.
    #[must_use]
    pub const fn settings(self) -> AxisValueSettings {
        self.settings
    }

    /// Alias useful to format adapters.
    #[must_use]
    pub const fn value_axis_settings(self) -> AxisValueSettings {
        self.settings
    }

    /// Return optional manual bounds.
    #[must_use]
    pub const fn bounds(self) -> AxisValueBounds {
        self.settings.bounds
    }

    /// Return optional step counts.
    #[must_use]
    pub const fn steps(self) -> AxisValueSteps {
        self.settings.steps
    }

    /// Return effective scale; absent native field is linear.
    #[must_use]
    pub const fn scale(self) -> Scale {
        self.settings.scale
    }

    /// Return the adjacent decades field without interpreting it.
    #[must_use]
    pub const fn decades(self) -> Option<i32> {
        self.decades
    }

    /// Whether field 8 was explicitly present in the source.
    #[must_use]
    pub const fn scale_present(self) -> bool {
        self.scale_present
    }

    /// Return the explicitly present scale, if any.
    #[must_use]
    pub fn explicit_scale(self) -> Option<Scale> {
        self.scale_present.then_some(self.settings.scale)
    }

    /// Return exact caller-owned bytes used by the snapshot.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Presence-preserving rewrite request for the five settings fields.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct AxisValueSettingsWrite {
    pub(super) bounds: ComponentUpdate<AxisValueBounds>,
    pub(super) steps: ComponentUpdate<AxisValueSteps>,
    pub(super) scale: ScaleUpdate,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum ComponentUpdate<T> {
    Preserve,
    Replace(T),
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum ScaleUpdate {
    Preserve,
    Replace { value: Scale, explicit: bool },
    Clear,
}

impl AxisValueSettingsWrite {
    /// Start a source-preserving rewrite.
    #[must_use]
    pub const fn preserve() -> Self {
        Self {
            bounds: ComponentUpdate::Preserve,
            steps: ComponentUpdate::Preserve,
            scale: ScaleUpdate::Preserve,
        }
    }

    /// Replace all semantic settings, retaining effective linear defaults.
    #[must_use]
    pub const fn new(settings: AxisValueSettings) -> Self {
        Self {
            bounds: ComponentUpdate::Replace(settings.bounds),
            steps: ComponentUpdate::Replace(settings.steps),
            scale: ScaleUpdate::Replace {
                value: settings.scale,
                explicit: true,
            },
        }
    }

    /// Replace bounds while preserving steps and scale.
    #[must_use]
    pub const fn with_bounds(mut self, bounds: AxisValueBounds) -> Self {
        self.bounds = ComponentUpdate::Replace(bounds);
        self
    }

    /// Replace steps while preserving bounds and scale.
    #[must_use]
    pub const fn with_steps(mut self, steps: AxisValueSteps) -> Self {
        self.steps = ComponentUpdate::Replace(steps);
        self
    }

    /// Set the effective scale. Linear is not forced into an absent field.
    #[must_use]
    pub const fn with_scale(mut self, scale: Scale) -> Self {
        self.scale = ScaleUpdate::Replace {
            value: scale,
            explicit: false,
        };
        self
    }

    /// Set an explicitly present native scale, including linear.
    #[must_use]
    pub const fn with_explicit_scale(mut self, scale: Scale) -> Self {
        self.scale = ScaleUpdate::Replace {
            value: scale,
            explicit: true,
        };
        self
    }

    /// Remove field 8, restoring native automatic/default scale presence.
    #[must_use]
    pub const fn clear_scale(mut self) -> Self {
        self.scale = ScaleUpdate::Clear;
        self
    }

    /// Return a request that replaces all components.
    #[must_use]
    pub const fn replace(settings: AxisValueSettings) -> Self {
        Self::new(settings)
    }
}
