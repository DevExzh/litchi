//! Keep the handwritten cell routes and bounded writers tied to their projections.

use super::projections::check_codec;

const NO_ENCODING: &[&str] = &[
    "prost::",
    "to_owned_message",
    "encode_to_vec",
    "try_encode",
    ".encode(",
];

#[test]
fn cell_modules_are_hidden() {
    let table = super::fs::read_to_string("src/table/mod.rs").unwrap();
    for name in ["cells", "dimension"] {
        let declaration = format!("#[doc(hidden)]\npub mod {name};");
        assert_eq!(table.matches(&declaration).count(), 1, "{name}");
    }
    let modules = super::fs::read_to_string("src/table/cells/mod.rs").unwrap();
    for name in [
        "control",
        "currency_format",
        "date_time_format",
        "dependency",
        "duration_format",
        "fraction_format",
        "number_format",
        "percentage_format",
        "pop_up_menu",
        "scientific_format",
        "storage",
        "text_format",
    ] {
        let declaration = format!("#[doc(hidden)]\npub mod {name};");
        assert_eq!(modules.matches(&declaration).count(), 1, "{name}");
    }
}

#[test]
fn table_cell_routing_and_encoding() {
    let storage = check_codec("table/cells/storage", &[], NO_ENCODING);
    let dependency = check_codec("table/cells/dependency", &[], NO_ENCODING);
    let source = format!("{storage}\n{dependency}");
    assert!(!source.contains("RepeatedView"));
    for marker in [
        "pub fn decode_table_model(",
        "pub fn decode_data_store(",
        "pub fn decode_tile_storage(",
        "pub fn decode_tile(",
        "pub fn decode_tile_row_info(",
        "pub fn decode_header_storage(",
        "pub fn decode_header_storage_bucket(",
        "pub fn decode_header(",
        "pub fn rewrite_header_storage_bucket_sizes(",
        "pub fn plan_header_storage_bucket_sizes<'source>(",
        "pub fn execute_header_storage_bucket_size_plan(",
        "pub fn decode_table_data_list(",
        "pub fn decode_table_data_list_entry(",
        "pub fn decode_table_data_list_segment(",
        "pub fn decode_calculation_engine(",
        "pub fn decode_dependency_tracker(",
        "pub fn decode_formula_owner_dependencies(",
        "pub fn decode_cell_record(",
        "pub fn decode_cell_record_tile(",
        "pub fn decode_range_back_dependency(",
        "pub fn decode_range_precedents_tile(",
        "pub fn decode_from_to_range(",
        "pub fn decode_expanded_edges(",
        "pub fn decode_cell_coordinate(",
        "pub fn decode_range_reference(",
        "pub fn decode_internal_range_reference(",
        "pub trait StorageVisitor",
        "pub struct HeaderRecord<'source>",
        "fn visit_header_record(&mut self, record: HeaderRecord<'_>)",
        "pub trait DependencyVisitor",
        "if snapshot.deprecated_is_external == Some(true)",
        "payloads: <redacted>",
    ] {
        assert!(source.contains(marker), "{marker}");
    }
}

#[test]
fn table_data_list_segment_fields() {
    let source = check_codec("table/cells/storage", &[], &[]);
    for marker in [
        "if view.list_type != snapshot.list_type || view.key_range != snapshot.key_range {",
        "pub struct TableDataListSegmentSnapshot<'source> {",
        "key_range_location: u32,",
        "key_range_length: u32,",
        "pub fn decode_table_data_list_segment_with_visitor<'source>(",
        "fn decode_table_data_list_segment_in<'source>(",
        "let mut key_range = None;",
        "let mut key_range_location = None;",
        "let mut key_range_length = None;",
        "let (location, length) = decode_range(raw, budget, child_depth)?;",
        "key_range = Some(raw);",
        "3 => visitor.visit_list_entry(decode_table_data_list_entry_in(",
        "key_range_location: key_range_location.ok_or_else(DecodeError::invalid)?,",
        "key_range_length: key_range_length.ok_or_else(DecodeError::invalid)?,",
    ] {
        assert!(source.contains(marker), "{marker}");
    }
}

#[test]
fn pop_up_menu_routing_and_encoding() {
    check_codec(
        "table/cells/pop_up_menu",
        &[
            "pub struct PopUpMenuModelSnapshot<'source>",
            "pub struct CellSpecSnapshot<'source>",
            "pub fn decode_popup_menu_model(",
            "pub fn decode_popup_menu_model_with_report(",
            "pub fn decode_cell_spec(",
            "pub fn prepare_popup_menu_model_write<'items>(",
            "pub fn prepare_cell_spec_write(",
            "pub struct RewriteExecutionRequirements",
            "pub struct RewriteExecutionLimits",
            "pub struct PreparedPopUpMenuModelWrite",
            "pub struct PreparedCellSpecWrite",
            "const POPUP_INTERACTION_TYPE: u32 = 7;",
        ],
        NO_ENCODING,
    );
}

#[test]
fn control_routing_and_encoding() {
    check_codec(
        "table/cells/pop_up_menu",
        &[
            "pub const STEPPER_INTERACTION_TYPE: u32 = 4;",
            "pub const SLIDER_INTERACTION_TYPE: u32 = 5;",
            "pub const STAR_RATING_INTERACTION_TYPE: u32 = 6;",
            "pub const CHECKBOX_INTERACTION_TYPE: u32 = 8;",
            "pub struct ControlCellSpecSnapshot<'source>",
            "pub struct ControlFormatSnapshot<'source>",
            "pub struct ControlFormatWrite<'source>",
            "pub fn decode_control_cell_spec_with_report(",
            "pub fn decode_control_format_with_report(",
            "pub fn prepare_control_cell_spec_write(",
            "pub struct PreparedControlCellSpecWrite",
            "pub fn prepare_control_format_write(",
            "pub fn prepare_control_format_write_fields<'source>(",
            "pub struct PreparedControlFormatWrite",
            "pub fn canonical_control_format_fields(",
            "fn validate_control_cell_spec_values(",
            "fn emit_fixed64_field(",
            "pub struct RewriteExecutionRequirements",
            "pub struct RewriteExecutionLimits",
            "pub const NATIVE_NUMBER_FORMAT_TYPE: u32 = 256;",
            "pub const NATIVE_CURRENCY_FORMAT_TYPE: u32 = 257;",
            "pub const NATIVE_PERCENTAGE_FORMAT_TYPE: u32 = 258;",
            "pub const NATIVE_SCIENTIFIC_FORMAT_TYPE: u32 = 259;",
            "pub const NATIVE_FRACTION_FORMAT_TYPE: u32 = 262;",
            "pub const NATIVE_SCIENTIFIC_NEGATIVE_STYLE: u32 = 0;",
            "pub const NATIVE_SCIENTIFIC_SHOW_THOUSANDS_SEPARATOR: bool = false;",
            "pub const NATIVE_AUTOMATIC_DECIMAL_PLACES: u32 = 253;",
            "pub struct NumberFormatSnapshot<'source>",
            "pub struct NumberFormatWrite",
            "pub(crate) fn decode_decimal_format_with_report(",
            "pub(crate) fn prepare_decimal_format_rewrite<'source>(",
            "pub(crate) fn prepare_decimal_format_write(",
            "pub(crate) fn rewrite_decimal_format(",
            "pub(crate) fn canonical_decimal_format(",
            "pub(crate) fn decode_currency_format_with_report(",
            "pub(crate) fn prepare_currency_format_rewrite<'source>(",
            "pub(crate) fn prepare_currency_format_write<'source>(",
            "pub(crate) fn rewrite_currency_format(",
            "pub(crate) fn canonical_currency_format(",
            "pub(crate) fn decode_fraction_format_with_report(",
            "pub(crate) fn prepare_fraction_format_rewrite<'source>(",
            "pub(crate) fn prepare_fraction_format_write(",
            "pub(crate) fn rewrite_fraction_format(",
            "pub(crate) fn canonical_fraction_format(",
            "pub fn decode_number_format_with_report(",
            "pub fn prepare_number_format_rewrite<'source>(",
            "pub struct PreparedNumberFormatRewrite<'source>",
            "pub fn prepare_number_format_write(",
            "pub fn canonical_number_format(",
            "pub struct PreparedNumberFormatWrite",
        ],
        NO_ENCODING,
    );
    check_codec(
        "table/cells/control",
        &[
            "pub use crate::table::cells::pop_up_menu::{\n    CHECKBOX_INTERACTION_TYPE",
            "PreparedControlCellSpecWrite as PreparedCellSpecWrite",
            "PreparedControlFormatWrite as PreparedFormatWrite",
            "ControlFormatSnapshot, ControlFormatWrite,",
            "decode_control_cell_spec, decode_control_cell_spec_with_report, decode_control_format",
            "decode_control_format_with_report",
            "prepare_control_cell_spec_write as prepare_cell_spec_write",
            "prepare_control_format_write_fields as prepare_format_write_fields",
            "canonical_control_format_fields as canonical_format_fields",
            "rewrite_control_format_fields as rewrite_format_fields",
            "NumberFormatSnapshot, NumberFormatWrite, PreparedNumberFormatRewrite,",
            "PreparedNumberFormatWrite, canonical_number_format, decode_number_format,",
            "decode_number_format_with_report, prepare_number_format_append, prepare_number_format_rewrite,",
            "prepare_number_format_write, rewrite_number_format, rewrite_table_cell_number_format,",
            "pub use crate::table::cells::percentage_format::{",
            "canonical_percentage_format, decode_percentage_format, decode_percentage_format_with_report,",
            "pub use crate::table::cells::currency_format::{",
            "canonical_currency_format, decode_currency_format, decode_currency_format_with_report,",
            "pub use crate::table::cells::scientific_format::{",
            "canonical_scientific_format, decode_scientific_format, decode_scientific_format_with_report,",
        ],
        NO_ENCODING,
    );
    check_codec(
        "table/cells/percentage_format",
        &[
            "use crate::table::cells::pop_up_menu as core;",
            "pub use core::NATIVE_PERCENTAGE_FORMAT_TYPE;",
            "pub const MAX_PERCENTAGE_DECIMAL_PLACES: u32 = core::MAX_NUMBER_DECIMAL_PLACES;",
            "pub struct PercentageFormatSnapshot<'source>(",
            "pub struct PercentageFormatWrite(core::NumberFormatWrite);",
            "pub const fn from_snapshot(snapshot: PercentageFormatSnapshot<'_>)",
            "pub struct PreparedPercentageFormatRewrite<'source>(",
            "pub struct PreparedPercentageFormatWrite(core::PreparedNumberFormatWrite);",
            "pub fn decode_percentage_format(",
            "pub fn decode_percentage_format_with_report(",
            "pub fn prepare_percentage_format_rewrite<'source>(",
            "pub fn rewrite_percentage_format(",
            "pub fn prepare_percentage_format_write(",
            "pub use prepare_percentage_format_write as prepare_percentage_format_append;",
            "pub fn canonical_percentage_format(",
            "pub use rewrite_percentage_format as rewrite_table_cell_percentage_format;",
            "core::decode_decimal_format(source, NATIVE_PERCENTAGE_FORMAT_TYPE,",
            "core::decode_decimal_format_with_report(source, NATIVE_PERCENTAGE_FORMAT_TYPE,",
            "core::prepare_decimal_format_rewrite(source, write.0, NATIVE_PERCENTAGE_FORMAT_TYPE",
            "core::rewrite_decimal_format(source, write.0, NATIVE_PERCENTAGE_FORMAT_TYPE",
            "core::prepare_decimal_format_write(write.0, NATIVE_PERCENTAGE_FORMAT_TYPE,",
            "core::canonical_decimal_format(write.0, NATIVE_PERCENTAGE_FORMAT_TYPE,",
            ".map(PreparedPercentageFormatRewrite)",
        ],
        NO_ENCODING,
    );
    check_codec(
        "table/cells/currency_format",
        &[
            "use crate::table::cells::pop_up_menu as core;",
            "pub use core::NATIVE_CURRENCY_FORMAT_TYPE;",
            "pub const MAX_CURRENCY_DECIMAL_PLACES: u32 = core::MAX_NUMBER_DECIMAL_PLACES;",
            "pub struct CurrencyFormatSnapshot<'source>(",
            "pub struct CurrencyFormatWrite<'source>(core::CurrencyFormatWrite<'source>);",
            "pub const fn from_snapshot(snapshot: CurrencyFormatSnapshot<'source>)",
            "pub struct PreparedCurrencyFormatRewrite<'source>(",
            "pub struct PreparedCurrencyFormatWrite<'source>(",
            "pub fn decode_currency_format(",
            "pub fn decode_currency_format_with_report(",
            "pub fn prepare_currency_format_rewrite<'source>(",
            "pub fn rewrite_currency_format(",
            "pub fn prepare_currency_format_write<'source>(",
            "pub use prepare_currency_format_write as prepare_currency_format_append;",
            "pub fn canonical_currency_format(",
            "pub use rewrite_currency_format as rewrite_table_cell_currency_format;",
            "core::decode_currency_format(source, options)",
            "core::decode_currency_format_with_report(source, options)",
            "core::prepare_currency_format_rewrite(source, write.0, options)",
            "core::rewrite_currency_format(source, write.0, options)",
            "core::prepare_currency_format_write(write.0, options)",
            "core::canonical_currency_format(write.0, options)",
            ".map(CurrencyFormatSnapshot)",
            ".map(PreparedCurrencyFormatRewrite)",
            ".map(PreparedCurrencyFormatWrite)",
        ],
        NO_ENCODING,
    );
    check_codec(
        "table/cells/scientific_format",
        &[
            "use crate::table::cells::pop_up_menu as core;",
            "pub use core::NATIVE_SCIENTIFIC_FORMAT_TYPE;",
            "pub use core::NATIVE_AUTOMATIC_DECIMAL_PLACES;",
            "pub const MAX_SCIENTIFIC_DECIMAL_PLACES: u32 = core::MAX_NUMBER_DECIMAL_PLACES;",
            "pub use core::NATIVE_SCIENTIFIC_NEGATIVE_STYLE;",
            "pub use core::NATIVE_SCIENTIFIC_SHOW_THOUSANDS_SEPARATOR;",
            "pub struct ScientificFormatSnapshot<'source>(",
            "pub struct ScientificFormatWrite(core::NumberFormatWrite);",
            "pub const fn from_snapshot(snapshot: ScientificFormatSnapshot<'_>)",
            "pub struct PreparedScientificFormatRewrite<'source>(",
            "pub struct PreparedScientificFormatWrite(core::PreparedNumberFormatWrite);",
            "pub fn decode_scientific_format(",
            "pub fn decode_scientific_format_with_report(",
            "pub fn prepare_scientific_format_rewrite<'source>(",
            "pub fn rewrite_scientific_format(",
            "pub fn prepare_scientific_format_write(",
            "pub use prepare_scientific_format_write as prepare_scientific_format_append;",
            "pub fn canonical_scientific_format(",
            "pub use rewrite_scientific_format as rewrite_table_cell_scientific_format;",
            "core::decode_decimal_format(source, NATIVE_SCIENTIFIC_FORMAT_TYPE,",
            "core::decode_decimal_format_with_report(source, NATIVE_SCIENTIFIC_FORMAT_TYPE,",
            "core::prepare_decimal_format_rewrite(source, write.0, NATIVE_SCIENTIFIC_FORMAT_TYPE",
            "core::rewrite_decimal_format(source, write.0, NATIVE_SCIENTIFIC_FORMAT_TYPE",
            "core::prepare_decimal_format_write(write.0, NATIVE_SCIENTIFIC_FORMAT_TYPE",
            "core::canonical_decimal_format(write.0, NATIVE_SCIENTIFIC_FORMAT_TYPE",
            ".map(PreparedScientificFormatRewrite)",
            ".map(PreparedScientificFormatWrite)",
        ],
        NO_ENCODING,
    );
    check_codec(
        "table/cells/fraction_format",
        &[
            "use crate::table::cells::pop_up_menu as core;",
            "pub use core::NATIVE_FRACTION_FORMAT_TYPE;",
            "pub use core::NATIVE_FRACTION_UP_TO_ONE_DIGIT;",
            "pub use core::NATIVE_FRACTION_UP_TO_TWO_DIGITS;",
            "pub use core::NATIVE_FRACTION_UP_TO_THREE_DIGITS;",
            "pub use core::NATIVE_FRACTION_HALVES;",
            "pub use core::NATIVE_FRACTION_QUARTERS;",
            "pub use core::NATIVE_FRACTION_EIGHTHS;",
            "pub use core::NATIVE_FRACTION_SIXTEENTHS;",
            "pub use core::NATIVE_FRACTION_TENTHS;",
            "pub use core::NATIVE_FRACTION_HUNDREDTHS;",
            "pub struct FractionFormatSnapshot<'source>(",
            "pub struct FractionFormatWrite(core::FractionFormatWrite);",
            "pub const fn from_snapshot(snapshot: FractionFormatSnapshot<'_>)",
            "pub struct PreparedFractionFormatRewrite<'source>(",
            "pub struct PreparedFractionFormatWrite(core::PreparedFractionFormatWrite);",
            "pub fn decode_fraction_format(",
            "pub fn decode_fraction_format_with_report(",
            "pub fn prepare_fraction_format_rewrite<'source>(",
            "pub fn rewrite_fraction_format(",
            "pub fn prepare_fraction_format_write(",
            "pub use prepare_fraction_format_write as prepare_fraction_format_append;",
            "pub fn canonical_fraction_format(",
            "pub use rewrite_fraction_format as rewrite_table_cell_fraction_format;",
            "core::decode_fraction_format(source, options)",
            "core::decode_fraction_format_with_report(source, options)",
            "core::prepare_fraction_format_rewrite(source, write.0, options)",
            "core::rewrite_fraction_format(source, write.0, options)",
            ".map(PreparedFractionFormatRewrite)",
            ".map(PreparedFractionFormatWrite)",
        ],
        NO_ENCODING,
    );
    for kind in ["Percentage", "Currency", "Scientific", "Fraction"] {
        let codec = format!("table/cells/{}_format", kind.to_lowercase());
        let source = check_codec(&codec, &[], &[]);
        assert!(!source.contains(&format!("pub type {kind}Format")));
        assert!(!source.contains(&format!("pub type Prepared{kind}Format")));
    }
}

#[test]
fn text_format_routing_and_encoding() {
    check_codec(
        "table/cells/text_format",
        &[
            "pub const EXPLICIT_TEXT_FORMAT: u16 = 0x0080;",
            "pub const EXPLICIT_CONVERTED_TEXT_FORMAT: u16 = 0x0081;",
            "pub const TEXT_CELL_FORMAT_KIND: u32 = 5;",
            "pub enum TextFormatEncoding",
            "pub struct TextFormatSnapshot<'source>",
            "pub struct TextFormatWrite(core::TextFormatWrite);",
            "pub struct PreparedTextFormatRewrite<'source>",
            "pub struct PreparedTextFormatWrite(core::PreparedTextFormatWrite);",
            "pub fn decode_text_format(",
            "pub fn decode_text_format_with_report(",
            "pub fn decode_text_format_encoding(",
            "pub fn prepare_text_format_rewrite<'source>(",
            "pub fn rewrite_text_format(",
            "pub fn prepare_text_format_write(",
            "pub use prepare_text_format_write as prepare_text_format_append;",
            "pub fn canonical_text_format(",
            "pub use rewrite_text_format as rewrite_table_cell_text_format;",
            "core::decode_text_format(source, options)",
            "core::decode_text_format_with_report(source, options)",
            "core::prepare_text_format_rewrite(source, write.0, options)",
            "core::canonical_text_format(write.0, options)",
        ],
        NO_ENCODING,
    );
}

#[test]
fn date_time_format_routing_and_encoding() {
    check_codec(
        "table/cells/date_time_format",
        &[
            "pub use core::NATIVE_DATE_TIME_FORMAT_TYPE;",
            "pub use core::{",
            "pub struct DateTimeFormatSnapshot<'source>",
            "pub struct DateTimeFormatWrite<'source>",
            "pub struct PreparedDateTimeFormatRewrite<'source>",
            "pub struct PreparedDateTimeFormatWrite<'source>",
            "pub fn decode_date_time_format(",
            "pub fn decode_date_time_format_with_report(",
            "pub fn prepare_date_time_format_rewrite<'source>(",
            "pub fn rewrite_date_time_format(",
            "pub fn prepare_date_time_format_write<'source>(",
            "pub use prepare_date_time_format_write as prepare_date_time_format_append;",
            "pub fn canonical_date_time_format(",
            "pub use rewrite_date_time_format as rewrite_table_cell_date_time_format;",
            "core::decode_date_time_format(source, options)",
            "core::prepare_date_time_format_rewrite(source, write.0, options)",
            "core::canonical_date_time_format(write.0, options)",
        ],
        NO_ENCODING,
    );
}

#[test]
fn duration_format_routing_and_encoding() {
    let source = check_codec("table/cells/duration_format", &[], NO_ENCODING);
    for marker in [
        "use crate::table::cells::pop_up_menu as core;",
        "pub use core::NATIVE_DURATION_FORMAT_TYPE;",
        "pub use core::NATIVE_DURATION_STYLE_COLON;",
        "pub use core::NATIVE_DURATION_STYLE_ABBREVIATED;",
        "pub use core::NATIVE_DURATION_STYLE_FULL_NAMES;",
        "pub use core::NATIVE_DURATION_UNIT_WEEKS;",
        "pub use core::NATIVE_DURATION_UNIT_DAYS;",
        "pub use core::NATIVE_DURATION_UNIT_HOURS;",
        "pub use core::NATIVE_DURATION_UNIT_MINUTES;",
        "pub use core::NATIVE_DURATION_UNIT_SECONDS;",
        "pub use core::NATIVE_DURATION_UNIT_MILLISECONDS;",
        "pub enum DurationStyle",
        "pub enum DurationUnit",
        "pub struct DurationFormatSnapshot<'source>",
        "pub struct DurationFormatWrite(core::DurationFormatWrite);",
        "pub struct PreparedDurationFormatRewrite<'source>",
        "pub struct PreparedDurationFormatWrite(core::PreparedDurationFormatWrite);",
        "pub fn decode_duration_format(",
        "pub fn decode_duration_format_with_report(",
        "pub fn prepare_duration_format_rewrite<'source>(",
        "pub fn rewrite_duration_format(",
        "pub fn prepare_duration_format_write(",
        "pub use prepare_duration_format_write as prepare_duration_format_append;",
        "pub fn canonical_duration_format(",
        "pub use rewrite_duration_format as rewrite_table_cell_duration_format;",
        "core::decode_duration_format(source, options)",
        "core::decode_duration_format_with_report(source, options)",
        "core::prepare_duration_format_rewrite(source, write.0, options)",
        "core::rewrite_duration_format(source, write.0, options)",
        "core::prepare_duration_format_write(write.0, options)",
        "core::canonical_duration_format(write.0, options)",
    ] {
        assert_eq!(
            super::lexed_source::rust_code_marker_count(&source, marker),
            1,
            "{marker}"
        );
    }
    let source = check_codec("table/cells/pop_up_menu", &[], NO_ENCODING);
    for marker in [
        "pub const NATIVE_DURATION_FORMAT_TYPE: u32 = 268;",
        "pub const NATIVE_DURATION_STYLE_COLON: u32 = 0;",
        "pub const NATIVE_DURATION_STYLE_ABBREVIATED: u32 = 1;",
        "pub const NATIVE_DURATION_STYLE_FULL_NAMES: u32 = 2;",
        "pub const NATIVE_DURATION_UNIT_WEEKS: u32 = 1;",
        "pub const NATIVE_DURATION_UNIT_DAYS: u32 = 2;",
        "pub const NATIVE_DURATION_UNIT_HOURS: u32 = 4;",
        "pub const NATIVE_DURATION_UNIT_MINUTES: u32 = 8;",
        "pub const NATIVE_DURATION_UNIT_SECONDS: u32 = 16;",
        "pub const NATIVE_DURATION_UNIT_MILLISECONDS: u32 = 32;",
        "pub(crate) fn decode_duration_format(",
        "pub(crate) fn decode_duration_format_with_report(",
        "fn scan_duration_format<'source>(",
        "fn buffa_duration_format_parity(",
        "pub(crate) fn prepare_duration_format_rewrite<'source>(",
        "pub(crate) fn rewrite_duration_format(",
        "pub(crate) fn prepare_duration_format_write(",
        "pub(crate) fn canonical_duration_format(",
        "fn verify_duration_format_candidate(",
    ] {
        assert_eq!(
            super::lexed_source::rust_code_marker_count(&source, marker),
            1,
            "{marker}"
        );
    }
}
