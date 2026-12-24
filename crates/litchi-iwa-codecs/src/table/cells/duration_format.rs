//! Neutral strict native Duration format seam for Numbers table-cell
//! adapters.
//!
//! Duration uses the shared source-preserving `FormatStructArchive` wire core
//! while keeping its style and unit vocabulary behind a nominal family
//! boundary. The complete source payload remains authoritative; generated
//! Buffa values never cross this module.

use std::fmt;

use crate::table::cells::pop_up_menu as core;

pub use core::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteOutput,
};

/// Native Numbers display-format discriminator for a duration cell.
pub use core::NATIVE_DURATION_FORMAT_TYPE;

/// Native duration style for colon-separated fields.
pub use core::NATIVE_DURATION_STYLE_COLON;

/// Native duration style for abbreviated unit symbols.
pub use core::NATIVE_DURATION_STYLE_ABBREVIATED;

/// Native duration style for complete unit names.
pub use core::NATIVE_DURATION_STYLE_FULL_NAMES;

/// Native duration unit bit for weeks.
pub use core::NATIVE_DURATION_UNIT_WEEKS;

/// Native duration unit bit for days.
pub use core::NATIVE_DURATION_UNIT_DAYS;

/// Native duration unit bit for hours.
pub use core::NATIVE_DURATION_UNIT_HOURS;

/// Native duration unit bit for minutes.
pub use core::NATIVE_DURATION_UNIT_MINUTES;

/// Native duration unit bit for seconds.
pub use core::NATIVE_DURATION_UNIT_SECONDS;

/// Native duration unit bit for milliseconds.
pub use core::NATIVE_DURATION_UNIT_MILLISECONDS;

/// The presentation styles accepted by native Numbers Duration.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(u32)]
pub enum DurationStyle {
    /// Display selected units as colon-separated fields.
    Colon = NATIVE_DURATION_STYLE_COLON,
    /// Display compact unit symbols.
    Abbreviated = NATIVE_DURATION_STYLE_ABBREVIATED,
    /// Display complete unit names.
    FullNames = NATIVE_DURATION_STYLE_FULL_NAMES,
}

impl DurationStyle {
    /// Convert a native wire value to a supported presentation style.
    #[must_use]
    pub const fn from_native(value: u32) -> Option<Self> {
        match value {
            NATIVE_DURATION_STYLE_COLON => Some(Self::Colon),
            NATIVE_DURATION_STYLE_ABBREVIATED => Some(Self::Abbreviated),
            NATIVE_DURATION_STYLE_FULL_NAMES => Some(Self::FullNames),
            _ => None,
        }
    }

    /// Return the exact unsigned value stored in field 7.
    #[must_use]
    pub const fn native_value(self) -> u32 {
        self as u32
    }
}

/// The unit bit values accepted by native Numbers Duration.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[repr(u32)]
pub enum DurationUnit {
    /// Weeks.
    Weeks = NATIVE_DURATION_UNIT_WEEKS,
    /// Days.
    Days = NATIVE_DURATION_UNIT_DAYS,
    /// Hours.
    Hours = NATIVE_DURATION_UNIT_HOURS,
    /// Minutes.
    Minutes = NATIVE_DURATION_UNIT_MINUTES,
    /// Seconds.
    Seconds = NATIVE_DURATION_UNIT_SECONDS,
    /// Milliseconds.
    Milliseconds = NATIVE_DURATION_UNIT_MILLISECONDS,
}

impl DurationUnit {
    /// Convert a native wire value to a supported unit.
    #[must_use]
    pub const fn from_native(value: u32) -> Option<Self> {
        match value {
            NATIVE_DURATION_UNIT_WEEKS => Some(Self::Weeks),
            NATIVE_DURATION_UNIT_DAYS => Some(Self::Days),
            NATIVE_DURATION_UNIT_HOURS => Some(Self::Hours),
            NATIVE_DURATION_UNIT_MINUTES => Some(Self::Minutes),
            NATIVE_DURATION_UNIT_SECONDS => Some(Self::Seconds),
            NATIVE_DURATION_UNIT_MILLISECONDS => Some(Self::Milliseconds),
            _ => None,
        }
    }

    /// Return the exact unsigned value stored in fields 15 or 16.
    #[must_use]
    pub const fn native_value(self) -> u32 {
        self as u32
    }
}

/// Borrowed scalar values for one strict native Duration format payload.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct DurationFormatSnapshot<'source>(core::DurationFormatSnapshot<'source>);

impl fmt::Debug for DurationFormatSnapshot<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("DurationFormatSnapshot")
            .field("format_type", &self.format_type())
            .field("duration_style", &self.duration_style())
            .field("style", &self.style())
            .field("duration_unit_largest", &self.duration_unit_largest())
            .field("largest_unit", &self.largest_unit())
            .field("duration_unit_smallest", &self.duration_unit_smallest())
            .field("smallest_unit", &self.smallest_unit())
            .field(
                "use_automatic_duration_units",
                &self.use_automatic_duration_units(),
            )
            .field("source_bytes", &self.raw().len())
            .finish()
    }
}

impl<'source> DurationFormatSnapshot<'source> {
    /// Borrow the original wire payload.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.0.raw()
    }

    /// Return the native Duration discriminator (`268`).
    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.0.format_type()
    }

    /// Return the native field-7 presentation style.
    #[must_use]
    pub const fn duration_style(self) -> u32 {
        self.0.duration_style()
    }

    /// Return the typed field-7 presentation style.
    #[must_use]
    pub const fn style(self) -> Option<DurationStyle> {
        DurationStyle::from_native(self.duration_style())
    }

    /// Return the native field-15 largest displayed unit.
    #[must_use]
    pub const fn duration_unit_largest(self) -> u32 {
        self.0.duration_unit_largest()
    }

    /// Return the typed field-15 largest displayed unit.
    #[must_use]
    pub const fn largest_unit(self) -> Option<DurationUnit> {
        DurationUnit::from_native(self.duration_unit_largest())
    }

    /// Return the native field-16 smallest displayed unit.
    #[must_use]
    pub const fn duration_unit_smallest(self) -> u32 {
        self.0.duration_unit_smallest()
    }

    /// Return the typed field-16 smallest displayed unit.
    #[must_use]
    pub const fn smallest_unit(self) -> Option<DurationUnit> {
        DurationUnit::from_native(self.duration_unit_smallest())
    }

    /// Return whether Numbers selects visible units automatically.
    #[must_use]
    pub const fn use_automatic_duration_units(self) -> bool {
        self.0.use_automatic_duration_units()
    }

    /// Return whether Numbers selects visible units automatically.
    #[must_use]
    pub const fn is_automatic(self) -> bool {
        self.use_automatic_duration_units()
    }
}

/// Scalar values accepted by the strict native Duration writer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DurationFormatWrite(core::DurationFormatWrite);

impl DurationFormatWrite {
    /// Construct a native Duration format update from its four wire values.
    #[must_use]
    pub const fn new(
        duration_style: u32,
        duration_unit_largest: u32,
        duration_unit_smallest: u32,
        use_automatic_duration_units: bool,
    ) -> Self {
        Self(core::DurationFormatWrite::new(
            duration_style,
            duration_unit_largest,
            duration_unit_smallest,
            use_automatic_duration_units,
        ))
    }

    /// Construct a native Duration update from typed values.
    #[must_use]
    pub const fn from_parts(
        style: DurationStyle,
        largest_unit: DurationUnit,
        smallest_unit: DurationUnit,
        automatic_units: bool,
    ) -> Self {
        Self::new(
            style.native_value(),
            largest_unit.native_value(),
            smallest_unit.native_value(),
            automatic_units,
        )
    }

    /// Copy the semantic values from a decoded Duration snapshot.
    #[must_use]
    pub const fn from_snapshot(snapshot: DurationFormatSnapshot<'_>) -> Self {
        Self(core::DurationFormatWrite::from_snapshot(snapshot.0))
    }

    /// Return the requested field-7 presentation style.
    #[must_use]
    pub const fn duration_style(self) -> u32 {
        self.0.duration_style()
    }

    /// Return the typed requested presentation style.
    #[must_use]
    pub const fn style(self) -> Option<DurationStyle> {
        DurationStyle::from_native(self.duration_style())
    }

    /// Return the requested field-15 largest displayed unit.
    #[must_use]
    pub const fn duration_unit_largest(self) -> u32 {
        self.0.duration_unit_largest()
    }

    /// Return the typed requested largest displayed unit.
    #[must_use]
    pub const fn largest_unit(self) -> Option<DurationUnit> {
        DurationUnit::from_native(self.duration_unit_largest())
    }

    /// Return the requested field-16 smallest displayed unit.
    #[must_use]
    pub const fn duration_unit_smallest(self) -> u32 {
        self.0.duration_unit_smallest()
    }

    /// Return the typed requested smallest displayed unit.
    #[must_use]
    pub const fn smallest_unit(self) -> Option<DurationUnit> {
        DurationUnit::from_native(self.duration_unit_smallest())
    }

    /// Return whether the requested format uses automatic unit selection.
    #[must_use]
    pub const fn use_automatic_duration_units(self) -> bool {
        self.0.use_automatic_duration_units()
    }

    /// Return whether the requested format uses automatic unit selection.
    #[must_use]
    pub const fn is_automatic(self) -> bool {
        self.use_automatic_duration_units()
    }

    /// Replace the requested presentation style.
    #[must_use]
    pub const fn with_duration_style(self, value: u32) -> Self {
        Self(self.0.with_duration_style(value))
    }

    /// Replace the requested presentation style with a typed value.
    #[must_use]
    pub const fn with_style(self, value: DurationStyle) -> Self {
        self.with_duration_style(value.native_value())
    }

    /// Replace the requested largest displayed unit.
    #[must_use]
    pub const fn with_duration_unit_largest(self, value: u32) -> Self {
        Self(self.0.with_duration_unit_largest(value))
    }

    /// Replace the requested largest displayed unit with a typed value.
    #[must_use]
    pub const fn with_largest_unit(self, value: DurationUnit) -> Self {
        self.with_duration_unit_largest(value.native_value())
    }

    /// Replace the requested smallest displayed unit.
    #[must_use]
    pub const fn with_duration_unit_smallest(self, value: u32) -> Self {
        Self(self.0.with_duration_unit_smallest(value))
    }

    /// Replace the requested smallest displayed unit with a typed value.
    #[must_use]
    pub const fn with_smallest_unit(self, value: DurationUnit) -> Self {
        self.with_duration_unit_smallest(value.native_value())
    }

    /// Replace the requested automatic-unit selection.
    #[must_use]
    pub const fn with_use_automatic_duration_units(self, value: bool) -> Self {
        Self(self.0.with_use_automatic_duration_units(value))
    }

    /// Replace the requested automatic-unit selection.
    #[must_use]
    pub const fn with_automatic(self, value: bool) -> Self {
        self.with_use_automatic_duration_units(value)
    }
}

/// Prepared source-preserving native Duration rewrite.
#[derive(Clone, Copy)]
pub struct PreparedDurationFormatRewrite<'source>(core::PreparedDurationFormatRewrite<'source>);

impl fmt::Debug for PreparedDurationFormatRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedDurationFormatRewrite")
            .field("prepared", &self.0)
            .finish()
    }
}

impl PreparedDurationFormatRewrite<'_> {
    /// Return the measured requirements that execution must be allowed.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.0.execution_requirements()
    }

    /// Return a report-shaped view of the prepared operation.
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        self.0.prepare_report()
    }

    /// Emit, strictly read back, and publish the source-preserving candidate.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        self.0.execute(limits)
    }
}

/// Prepared canonical native Duration append.
#[derive(Clone, Copy)]
pub struct PreparedDurationFormatWrite(core::PreparedDurationFormatWrite);

impl fmt::Debug for PreparedDurationFormatWrite {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedDurationFormatWrite")
            .field("prepared", &self.0)
            .finish()
    }
}

impl PreparedDurationFormatWrite {
    /// Return the finite measured requirements for execution.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.0.execution_requirements()
    }

    /// Return a report-shaped view of the prepared operation.
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        self.0.prepare_report()
    }

    /// Emit and strictly read back a canonical Duration payload.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        self.0.execute(limits)
    }
}

/// Strictly decode one native Duration `FormatStructArchive`.
pub fn decode_duration_format(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DurationFormatSnapshot<'_>, DecodeError> {
    core::decode_duration_format(source, options).map(DurationFormatSnapshot)
}

/// Strictly decode one native Duration format and return measured wire use.
pub fn decode_duration_format_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DurationFormatSnapshot<'_>, DecodeReport), DecodeError> {
    core::decode_duration_format_with_report(source, options)
        .map(|(snapshot, report)| (DurationFormatSnapshot(snapshot), report))
}

/// Prepare a source-preserving native Duration format rewrite.
pub fn prepare_duration_format_rewrite<'source>(
    source: &'source [u8],
    write: DurationFormatWrite,
    options: DecodeOptions,
) -> Result<PreparedDurationFormatRewrite<'source>, DecodeError> {
    core::prepare_duration_format_rewrite(source, write.0, options)
        .map(PreparedDurationFormatRewrite)
}

/// Rewrite one native Duration format while preserving unknown source fields
/// byte-for-byte.
pub fn rewrite_duration_format(
    source: &[u8],
    write: DurationFormatWrite,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    core::rewrite_duration_format(source, write.0, options)
}

/// Compatibility spelling for the table-cell Duration route.
pub use rewrite_duration_format as rewrite_table_cell_duration_format;

/// Prepare a canonical native Duration format payload for a new list entry.
pub fn prepare_duration_format_write(
    write: DurationFormatWrite,
    options: DecodeOptions,
) -> Result<PreparedDurationFormatWrite, DecodeError> {
    core::prepare_duration_format_write(write.0, options).map(PreparedDurationFormatWrite)
}

/// Prepare a canonical Duration append under the explicit append spelling.
pub use prepare_duration_format_write as prepare_duration_format_append;

/// Encode a canonical native Duration format payload for a new list entry.
pub fn canonical_duration_format(
    write: DurationFormatWrite,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    core::canonical_duration_format(write.0, options)
}

#[cfg(test)]
mod tests;
