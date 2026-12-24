use super::{
    CustomConditionIter, NATIVE_CUSTOM_FRACTION_SENTINEL, NATIVE_CUSTOM_NUMBER_FORMAT_TYPE,
};

/// A source-borrowed native UUID value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Uuid {
    pub(super) lower: u64,
    pub(super) upper: u64,
}

impl Uuid {
    /// Construct a UUID value for a canonical append or rewrite.
    #[must_use]
    pub const fn new(lower: u64, upper: u64) -> Self {
        Self { lower, upper }
    }

    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }

    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

/// Selected, source-borrowed `FormatStructArchive` values used by a custom
/// format entry.  Every selected field is required by the native custom
/// pattern shape; unselected native fields are rejected as cross-family data.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct FormatStructSnapshot<'source> {
    pub(super) source: &'source [u8],
    pub(super) format_type: u32,
    pub(super) show_thousands_separator: bool,
    pub(super) use_accounting_style: bool,
    pub(super) fraction_accuracy: u32,
    pub(super) custom_format_string: &'source str,
    pub(super) scale_factor: f64,
    pub(super) requires_fraction_replacement: bool,
    pub(super) decimal_width: u32,
    pub(super) min_integer_width: u32,
    pub(super) num_nonspace_integer_digits: u32,
    pub(super) num_nonspace_decimal_digits: u32,
    pub(super) index_from_right_last_integer: u32,
    pub(super) num_hash_decimal_digits: u32,
    pub(super) total_num_decimal_digits: u32,
    pub(super) is_complex: bool,
    pub(super) contains_integer_token: bool,
}

impl<'source> FormatStructSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }

    #[must_use]
    pub const fn show_thousands_separator(self) -> bool {
        self.show_thousands_separator
    }

    #[must_use]
    pub const fn use_accounting_style(self) -> bool {
        self.use_accounting_style
    }

    #[must_use]
    pub const fn fraction_accuracy(self) -> u32 {
        self.fraction_accuracy
    }

    #[must_use]
    pub const fn custom_format_string(self) -> &'source str {
        self.custom_format_string
    }

    #[must_use]
    pub const fn pattern(self) -> &'source str {
        self.custom_format_string
    }

    #[must_use]
    pub const fn scale_factor(self) -> f64 {
        self.scale_factor
    }

    #[must_use]
    pub const fn requires_fraction_replacement(self) -> bool {
        self.requires_fraction_replacement
    }

    #[must_use]
    pub const fn decimal_width(self) -> u32 {
        self.decimal_width
    }

    #[must_use]
    pub const fn min_integer_width(self) -> u32 {
        self.min_integer_width
    }

    #[must_use]
    pub const fn num_nonspace_integer_digits(self) -> u32 {
        self.num_nonspace_integer_digits
    }

    #[must_use]
    pub const fn num_nonspace_decimal_digits(self) -> u32 {
        self.num_nonspace_decimal_digits
    }

    #[must_use]
    pub const fn index_from_right_last_integer(self) -> u32 {
        self.index_from_right_last_integer
    }

    #[must_use]
    pub const fn num_hash_decimal_digits(self) -> u32 {
        self.num_hash_decimal_digits
    }

    #[must_use]
    pub const fn total_num_decimal_digits(self) -> u32 {
        self.total_num_decimal_digits
    }

    #[must_use]
    pub const fn is_complex(self) -> bool {
        self.is_complex
    }

    #[must_use]
    pub const fn contains_integer_token(self) -> bool {
        self.contains_integer_token
    }
}

/// Values accepted by the custom-format `FormatStructArchive` writer.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct FormatStructWrite<'source> {
    pub(super) format_type: u32,
    pub(super) show_thousands_separator: bool,
    pub(super) use_accounting_style: bool,
    pub(super) fraction_accuracy: u32,
    pub(super) custom_format_string: &'source str,
    pub(super) scale_factor: f64,
    pub(super) requires_fraction_replacement: bool,
    pub(super) decimal_width: u32,
    pub(super) min_integer_width: u32,
    pub(super) num_nonspace_integer_digits: u32,
    pub(super) num_nonspace_decimal_digits: u32,
    pub(super) index_from_right_last_integer: u32,
    pub(super) num_hash_decimal_digits: u32,
    pub(super) total_num_decimal_digits: u32,
    pub(super) is_complex: bool,
    pub(super) contains_integer_token: bool,
}

impl<'source> FormatStructWrite<'source> {
    /// Construct the canonical metadata for a custom pattern.
    #[must_use]
    pub fn new(format_type: u32, pattern: &'source str) -> Self {
        let contains_integer_token = format_type == NATIVE_CUSTOM_NUMBER_FORMAT_TYPE
            && pattern
                .chars()
                .any(|character| matches!(character, '#' | '0'));
        Self {
            format_type,
            show_thousands_separator: format_type == NATIVE_CUSTOM_NUMBER_FORMAT_TYPE
                && pattern.contains(','),
            use_accounting_style: false,
            fraction_accuracy: NATIVE_CUSTOM_FRACTION_SENTINEL,
            custom_format_string: pattern,
            scale_factor: 1.0,
            requires_fraction_replacement: false,
            decimal_width: 0,
            min_integer_width: 0,
            num_nonspace_integer_digits: 0,
            num_nonspace_decimal_digits: 0,
            index_from_right_last_integer: 0,
            num_hash_decimal_digits: 0,
            total_num_decimal_digits: 0,
            is_complex: false,
            contains_integer_token,
        }
    }

    /// Copy selected semantic values from a decoded snapshot.
    #[must_use]
    pub const fn from_snapshot(snapshot: FormatStructSnapshot<'source>) -> Self {
        Self {
            format_type: snapshot.format_type,
            show_thousands_separator: snapshot.show_thousands_separator,
            use_accounting_style: snapshot.use_accounting_style,
            fraction_accuracy: snapshot.fraction_accuracy,
            custom_format_string: snapshot.custom_format_string,
            scale_factor: snapshot.scale_factor,
            requires_fraction_replacement: snapshot.requires_fraction_replacement,
            decimal_width: snapshot.decimal_width,
            min_integer_width: snapshot.min_integer_width,
            num_nonspace_integer_digits: snapshot.num_nonspace_integer_digits,
            num_nonspace_decimal_digits: snapshot.num_nonspace_decimal_digits,
            index_from_right_last_integer: snapshot.index_from_right_last_integer,
            num_hash_decimal_digits: snapshot.num_hash_decimal_digits,
            total_num_decimal_digits: snapshot.total_num_decimal_digits,
            is_complex: snapshot.is_complex,
            contains_integer_token: snapshot.contains_integer_token,
        }
    }

    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }

    #[must_use]
    pub const fn custom_format_string(self) -> &'source str {
        self.custom_format_string
    }

    #[must_use]
    pub const fn pattern(self) -> &'source str {
        self.custom_format_string
    }

    #[must_use]
    pub const fn show_thousands_separator(self) -> bool {
        self.show_thousands_separator
    }

    #[must_use]
    pub const fn use_accounting_style(self) -> bool {
        self.use_accounting_style
    }

    #[must_use]
    pub const fn fraction_accuracy(self) -> u32 {
        self.fraction_accuracy
    }

    #[must_use]
    pub const fn scale_factor(self) -> f64 {
        self.scale_factor
    }

    #[must_use]
    pub const fn requires_fraction_replacement(self) -> bool {
        self.requires_fraction_replacement
    }

    #[must_use]
    pub const fn decimal_width(self) -> u32 {
        self.decimal_width
    }

    #[must_use]
    pub const fn min_integer_width(self) -> u32 {
        self.min_integer_width
    }

    #[must_use]
    pub const fn num_nonspace_integer_digits(self) -> u32 {
        self.num_nonspace_integer_digits
    }

    #[must_use]
    pub const fn num_nonspace_decimal_digits(self) -> u32 {
        self.num_nonspace_decimal_digits
    }

    #[must_use]
    pub const fn index_from_right_last_integer(self) -> u32 {
        self.index_from_right_last_integer
    }

    #[must_use]
    pub const fn num_hash_decimal_digits(self) -> u32 {
        self.num_hash_decimal_digits
    }

    #[must_use]
    pub const fn total_num_decimal_digits(self) -> u32 {
        self.total_num_decimal_digits
    }

    #[must_use]
    pub const fn is_complex(self) -> bool {
        self.is_complex
    }

    #[must_use]
    pub const fn contains_integer_token(self) -> bool {
        self.contains_integer_token
    }

    #[must_use]
    pub const fn with_show_thousands_separator(mut self, value: bool) -> Self {
        self.show_thousands_separator = value;
        self
    }

    #[must_use]
    pub const fn with_use_accounting_style(mut self, value: bool) -> Self {
        self.use_accounting_style = value;
        self
    }

    #[must_use]
    pub const fn with_fraction_accuracy(mut self, value: u32) -> Self {
        self.fraction_accuracy = value;
        self
    }

    #[must_use]
    pub const fn with_scale_factor(mut self, value: f64) -> Self {
        self.scale_factor = value;
        self
    }

    #[must_use]
    pub const fn with_requires_fraction_replacement(mut self, value: bool) -> Self {
        self.requires_fraction_replacement = value;
        self
    }

    #[must_use]
    pub const fn with_decimal_width(mut self, value: u32) -> Self {
        self.decimal_width = value;
        self
    }

    #[must_use]
    pub const fn with_min_integer_width(mut self, value: u32) -> Self {
        self.min_integer_width = value;
        self
    }

    #[must_use]
    pub const fn with_num_nonspace_integer_digits(mut self, value: u32) -> Self {
        self.num_nonspace_integer_digits = value;
        self
    }

    #[must_use]
    pub const fn with_num_nonspace_decimal_digits(mut self, value: u32) -> Self {
        self.num_nonspace_decimal_digits = value;
        self
    }

    #[must_use]
    pub const fn with_index_from_right_last_integer(mut self, value: u32) -> Self {
        self.index_from_right_last_integer = value;
        self
    }

    #[must_use]
    pub const fn with_num_hash_decimal_digits(mut self, value: u32) -> Self {
        self.num_hash_decimal_digits = value;
        self
    }

    #[must_use]
    pub const fn with_total_num_decimal_digits(mut self, value: u32) -> Self {
        self.total_num_decimal_digits = value;
        self
    }

    #[must_use]
    pub const fn with_is_complex(mut self, value: bool) -> Self {
        self.is_complex = value;
        self
    }

    #[must_use]
    pub const fn with_contains_integer_token(mut self, value: bool) -> Self {
        self.contains_integer_token = value;
        self
    }
}

/// One source-borrowed custom Number condition.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomConditionSnapshot<'source> {
    pub(super) source: &'source [u8],
    pub(super) condition_type: u32,
    pub(super) condition_value: Option<f32>,
    pub(super) condition_format: FormatStructSnapshot<'source>,
    pub(super) condition_value_dbl: Option<f64>,
}

impl<'source> CustomConditionSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn condition_type(self) -> u32 {
        self.condition_type
    }

    #[must_use]
    pub const fn condition_value(self) -> Option<f32> {
        self.condition_value
    }

    #[must_use]
    pub const fn condition_format(self) -> FormatStructSnapshot<'source> {
        self.condition_format
    }

    #[must_use]
    pub const fn condition_value_dbl(self) -> Option<f64> {
        self.condition_value_dbl
    }

    #[must_use]
    pub fn threshold(self) -> f64 {
        self.condition_value_dbl
            .unwrap_or_else(|| f64::from(self.condition_value.expect("validated condition value")))
    }
}

/// Values accepted by the custom condition writer.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomConditionWrite<'source> {
    pub(super) condition_type: u32,
    pub(super) condition_value: Option<f32>,
    pub(super) condition_format: FormatStructWrite<'source>,
    pub(super) condition_value_dbl: Option<f64>,
}

impl<'source> CustomConditionWrite<'source> {
    /// Construct one condition with exactly one optional threshold spelling.
    #[must_use]
    pub const fn new(
        condition_type: u32,
        condition_value: Option<f32>,
        condition_format: FormatStructWrite<'source>,
        condition_value_dbl: Option<f64>,
    ) -> Self {
        Self {
            condition_type,
            condition_value,
            condition_format,
            condition_value_dbl,
        }
    }

    /// Construct a canonical double-threshold condition.
    #[must_use]
    pub const fn with_double(
        condition_type: u32,
        threshold: f64,
        condition_format: FormatStructWrite<'source>,
    ) -> Self {
        Self::new(condition_type, None, condition_format, Some(threshold))
    }

    #[must_use]
    pub const fn condition_type(self) -> u32 {
        self.condition_type
    }

    #[must_use]
    pub const fn condition_value(self) -> Option<f32> {
        self.condition_value
    }

    #[must_use]
    pub const fn condition_format(self) -> FormatStructWrite<'source> {
        self.condition_format
    }

    #[must_use]
    pub const fn condition_value_dbl(self) -> Option<f64> {
        self.condition_value_dbl
    }
}

/// A source-borrowed custom-format archive.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomFormatSnapshot<'source> {
    pub(super) source: &'source [u8],
    pub(super) name: &'source str,
    pub(super) format_type_pre_bnc: u32,
    pub(super) default_format: FormatStructSnapshot<'source>,
    pub(super) conditions_start: usize,
    pub(super) conditions: usize,
    pub(super) format_type: u32,
}

impl<'source> CustomFormatSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn name(self) -> &'source str {
        self.name
    }

    #[must_use]
    pub const fn format_type_pre_bnc(self) -> u32 {
        self.format_type_pre_bnc
    }

    #[must_use]
    pub const fn default_format(self) -> FormatStructSnapshot<'source> {
        self.default_format
    }

    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }

    #[must_use]
    pub const fn condition_count(self) -> usize {
        self.conditions
    }

    /// Iterate conditions in their native wire order without materialising a
    /// vector.
    #[must_use]
    pub fn conditions(self) -> CustomConditionIter<'source> {
        CustomConditionIter {
            source: self.source,
            cursor: self.conditions_start,
            expected_format_type: self.format_type,
        }
    }

    /// Compatibility spelling for [`Self::conditions`].
    #[must_use]
    pub fn condition_iter(self) -> CustomConditionIter<'source> {
        self.conditions()
    }
}

/// Values accepted by the custom-format archive writer.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomFormatWrite<'source, 'conditions> {
    pub(super) name: &'source str,
    pub(super) format_type_pre_bnc: u32,
    pub(super) default_format: FormatStructWrite<'source>,
    pub(super) conditions: &'conditions [CustomConditionWrite<'source>],
    pub(super) format_type: u32,
}

impl<'source, 'conditions> CustomFormatWrite<'source, 'conditions> {
    /// Construct a custom-format archive value.
    #[must_use]
    pub const fn new(
        name: &'source str,
        format_type: u32,
        default_format: FormatStructWrite<'source>,
        conditions: &'conditions [CustomConditionWrite<'source>],
    ) -> Self {
        Self {
            name,
            format_type_pre_bnc: format_type,
            default_format,
            conditions,
            format_type,
        }
    }

    /// Copy a decoded archive's semantic values.
    #[must_use]
    pub const fn from_snapshot(snapshot: CustomFormatSnapshot<'source>) -> Self {
        // The caller supplies the condition slice when it needs a complete
        // rewrite.  The empty slice is useful for the common Text/DateTime
        // shape and is rejected for a Number archive when conditions exist.
        Self::new(
            snapshot.name,
            snapshot.format_type,
            FormatStructWrite::from_snapshot(snapshot.default_format),
            &[],
        )
    }

    #[must_use]
    pub const fn name(self) -> &'source str {
        self.name
    }

    #[must_use]
    pub const fn format_type_pre_bnc(self) -> u32 {
        self.format_type_pre_bnc
    }

    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }

    #[must_use]
    pub const fn default_format(self) -> FormatStructWrite<'source> {
        self.default_format
    }

    #[must_use]
    pub const fn conditions(self) -> &'conditions [CustomConditionWrite<'source>] {
        self.conditions
    }

    #[must_use]
    pub const fn with_conditions(
        mut self,
        conditions: &'conditions [CustomConditionWrite<'source>],
    ) -> Self {
        self.conditions = conditions;
        self
    }

    #[must_use]
    pub const fn with_name(mut self, name: &'source str) -> Self {
        self.name = name;
        self
    }
}
