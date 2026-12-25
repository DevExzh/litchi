use super::*;
use crate::table::cells::currency_format as currency_codec;
use crate::table::cells::percentage_format as percentage_codec;

fn options() -> DecodeOptions {
    DecodeOptions::new(16 * 1024, 16 * 1024, 16 * 1024, 64 * 1024, 64, 16, 64, 4096)
}

#[test]
fn canonical_model_roundtrips_nil_and_strings() {
    let items = ["Low", "High"];
    let output = canonical_popup_menu_model(&items, options()).expect("canonical model");
    let (snapshot, report) =
        decode_popup_menu_model_with_report(output.bytes(), options()).expect("decode model");
    assert!(snapshot.has_nil_sentinel());
    assert_eq!(snapshot.item_count(), 2);
    assert_eq!(
        snapshot
            .items()
            .map(PopUpMenuItem::value)
            .collect::<Vec<_>>(),
        items
    );
    assert_eq!(report.input_bytes(), output.bytes().len());
    assert_eq!(report.text_bytes(), 7);
}

#[test]
fn canonical_cell_spec_roundtrips_reference_and_selection() {
    let output = canonical_cell_spec(41, true, options()).expect("canonical cell spec");
    let (snapshot, report) =
        decode_cell_spec_with_report(output.bytes(), options()).expect("decode cell spec");
    assert_eq!(snapshot.interaction_type(), POPUP_INTERACTION_TYPE);
    assert_eq!(snapshot.popup_model().identifier(), 41);
    assert!(snapshot.starts_with_first());
    assert_eq!(report.references(), 1);
}

#[test]
fn cell_spec_unknown_fields_are_raw_preserved_without_buffa_rejection() {
    let output = canonical_cell_spec(41, true, options()).expect("canonical cell spec");
    let mut source = output.bytes().to_vec();
    source.extend_from_slice(&[0xa0, 0x06, 0x81, 0x00]);
    let snapshot = decode_cell_spec(&source, options()).expect("opaque unknown field");
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.popup_model().identifier(), 41);
}

#[test]
fn strict_model_rejects_deprecated_item_and_missing_sentinel() {
    let items = ["One"];
    let output = canonical_popup_menu_model(&items, options()).expect("canonical model");
    let mut deprecated = output.bytes().to_vec();
    deprecated.extend_from_slice(&[0x0a, 0x00]);
    assert!(decode_popup_menu_model(&deprecated, options()).is_err());

    let mut missing = output.bytes().to_vec();
    // The first field is the two-byte nil payload wrapped in field 2.
    assert_eq!(&missing[..4], &[0x12, 0x02, 0x08, 0x01]);
    missing.drain(..4);
    assert!(decode_popup_menu_model(&missing, options()).is_err());
}

#[test]
fn strict_cell_spec_rejects_zero_or_duplicate_reference() {
    let mut zero = vec![0x08, 0x07, 0x32, 0x02, 0x08, 0x00, 0x38, 0x01];
    assert!(decode_cell_spec(&zero, options()).is_err());
    zero[5] = 0x01;
    zero.extend_from_slice(&[0x32, 0x02, 0x08, 0x02]);
    assert!(decode_cell_spec(&zero, options()).is_err());
}

#[test]
fn strict_cell_spec_rejects_deprecated_reference_presence_even_at_defaults() {
    let output = canonical_cell_spec(41, false, options()).expect("canonical cell spec");

    let mut deprecated_type = output.bytes().to_vec();
    deprecated_type[3] += 2;
    deprecated_type.splice(6..6, [REFERENCE_TYPE_FIELD as u8 * 2, 0]);
    assert!(decode_cell_spec(&deprecated_type, options()).is_err());

    let mut deprecated_external = output.bytes().to_vec();
    deprecated_external[3] += 2;
    deprecated_external.splice(6..6, [REFERENCE_EXTERNAL_FIELD as u8 * 2, 0]);
    assert!(decode_cell_spec(&deprecated_external, options()).is_err());
}

#[test]
fn unknown_group_is_structurally_checked_and_raw_retained() {
    let items = ["One"];
    let output = canonical_popup_menu_model(&items, options()).expect("canonical model");
    let mut source = output.bytes().to_vec();
    // Unknown field 100, balanced start/end group with an unknown scalar.
    source.extend_from_slice(&[
        0xa0, 0x06, 0x81, 0x00, // unknown scalar value 1, deliberately overlong
        0xa3, 0x06, 0x08, 0x81, 0x00, 0xa4, 0x06,
    ]);
    let snapshot = decode_popup_menu_model(&source, options()).expect("unknown group");
    assert_eq!(snapshot.raw(), source.as_slice());

    let mut unterminated = source;
    unterminated.pop();
    assert!(decode_popup_menu_model(&unterminated, options()).is_err());
}

#[test]
fn unknown_group_fields_work_and_nesting_are_budgeted() {
    let items = ["One"];
    let output = canonical_popup_menu_model(&items, options()).expect("canonical model");
    let mut source = output.bytes().to_vec();
    source.extend_from_slice(&[
        0xa3, 0x06, // unknown group 100
        0xa3, 0x06, 0x08, 0x81, 0x00, 0xa4, 0x06, // nested group + scalar
        0xa4, 0x06,
    ]);
    let (_, report) =
        decode_popup_menu_model_with_report(&source, options()).expect("metered unknown group");
    assert!(report.fields() > 0);
    assert!(report.work_bytes() >= source.len());
    assert!(decode_popup_menu_model(&source, options().with_max_output_bytes(usize::MAX),).is_ok());
    let field_limited = DecodeOptions::new(
        options().max_message_bytes,
        options().max_output_bytes,
        report.fields() - 1,
        options().max_work_bytes,
        options().recursion_limit,
        options().max_references,
        options().max_items,
        options().max_text_bytes,
    );
    assert!(matches!(
        decode_popup_menu_model(&source, field_limited)
            .expect_err("nested field ceiling")
            .resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let work_limited = DecodeOptions::new(
        options().max_message_bytes,
        options().max_output_bytes,
        options().max_fields,
        report.work_bytes() - 1,
        options().recursion_limit,
        options().max_references,
        options().max_items,
        options().max_text_bytes,
    );
    assert!(matches!(
        decode_popup_menu_model(&source, work_limited)
            .expect_err("nested work ceiling")
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let nesting_limited = DecodeOptions::new(
        options().max_message_bytes,
        options().max_output_bytes,
        options().max_fields,
        options().max_work_bytes,
        1,
        options().max_references,
        options().max_items,
        options().max_text_bytes,
    );
    assert!(matches!(
        decode_popup_menu_model(&source, nesting_limited)
            .expect_err("nested depth ceiling")
            .resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

#[test]
fn visitor_streams_items_without_a_second_reported_parse() {
    struct Visitor {
        values: Vec<String>,
    }

    impl PopUpMenuVisitor for Visitor {
        fn visit_item(&mut self, item: PopUpMenuItem<'_>) -> Result<(), DecodeError> {
            self.values.push(item.value().to_owned());
            Ok(())
        }
    }

    let output = canonical_popup_menu_model(&["Low", "High"], options()).expect("canonical model");
    let mut visitor = Visitor { values: Vec::new() };
    let visitor_report =
        decode_popup_menu_model_with_visitor(output.bytes(), options(), &mut visitor)
            .expect("stream visitor");
    let (_, report) =
        decode_popup_menu_model_with_report(output.bytes(), options()).expect("ordinary report");
    assert_eq!(visitor.values, ["Low", "High"]);
    assert_eq!(visitor_report, report);
}

#[test]
fn prepared_model_exact_replay_and_minus_one_axes_fail_before_output() {
    let items = ["A", "B"];
    let prepared = prepare_popup_menu_model_write(&items, options()).expect("prepare");
    let requirements = prepared.execution_requirements();
    let exact = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("exact execute");
    assert_eq!(exact.bytes().len(), requirements.output_bytes());
    assert_eq!(exact.report().fields(), requirements.fields());
    assert_eq!(exact.report().work_bytes(), requirements.work_bytes());
    let (_, decoded_report) = decode_popup_menu_model_with_report(exact.bytes(), options())
        .expect("strict candidate verification");
    assert_eq!(decoded_report.fields(), requirements.fields());
    assert_eq!(
        decoded_report.work_bytes(),
        requirements.work_bytes() - requirements.output_bytes()
    );
    assert_eq!(decoded_report.max_depth(), requirements.max_depth());
    assert_eq!(decoded_report.items(), requirements.items());
    assert_eq!(decoded_report.text_bytes(), requirements.text_bytes());
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_output_bytes(requirements.output_bytes() - 1)
            )
            .expect_err("output ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::OutputBytes { .. }))
    );
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1)
            )
            .expect_err("field ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Fields { .. }))
    );
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1)
            )
            .expect_err("work ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Work { .. }))
    );
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_max_depth(requirements.max_depth() - 1)
            )
            .expect_err("depth ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Nesting { .. }))
    );
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements).with_items(requirements.items() - 1)
            )
            .expect_err("item ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Items { .. }))
    );
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_text_bytes(requirements.text_bytes() - 1)
            )
            .expect_err("text ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Text { .. }))
    );
    assert!(
        prepared
            .execute(RewriteExecutionLimits::exact(requirements).with_allocations(0))
            .expect_err("allocation ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Allocation { .. }))
    );
    assert!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_retained_bytes(requirements.retained_bytes() - 1)
            )
            .expect_err("retained ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::Retained { .. }))
    );
}

#[test]
fn prepared_cell_spec_exact_replay_and_reference_limit() {
    let prepared = prepare_cell_spec_write(91, false, options()).expect("prepare");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("execute");
    let snapshot = decode_cell_spec(output.bytes(), options()).expect("decode");
    assert_eq!(snapshot.popup_model().identifier(), 91);
    assert!(!snapshot.starts_with_first());
    let (_, decoded_report) = decode_cell_spec_with_report(output.bytes(), options())
        .expect("strict candidate verification");
    assert_eq!(decoded_report.fields(), requirements.fields());
    assert_eq!(
        decoded_report.work_bytes(),
        requirements.work_bytes() - requirements.output_bytes()
    );
    assert_eq!(decoded_report.max_depth(), requirements.max_depth());
    assert_eq!(decoded_report.references(), requirements.references());
    assert!(
        prepared
            .execute(RewriteExecutionLimits::exact(requirements).with_references(0))
            .expect_err("reference ceiling")
            .resource_limit()
            .is_some_and(|limit| matches!(limit, DecodeLimit::References { .. }))
    );
}

#[test]
fn strict_control_cell_specs_cover_checkbox_star_slider_and_stepper() {
    let cases = [
        (CHECKBOX_INTERACTION_TYPE, None, None, None),
        (
            STAR_RATING_INTERACTION_TYPE,
            Some(0.0),
            Some(5.0),
            Some(1.0),
        ),
        (SLIDER_INTERACTION_TYPE, Some(-1.0), Some(1.0), Some(0.25)),
        (STEPPER_INTERACTION_TYPE, Some(0.0), Some(10.0), Some(1.0)),
    ];
    for (interaction, minimum, maximum, increment) in cases {
        let output =
            canonical_control_cell_spec(interaction, minimum, maximum, increment, options())
                .expect("canonical control cell spec");
        let (snapshot, report) = decode_control_cell_spec_with_report(output.bytes(), options())
            .expect("decode control cell spec");
        assert_eq!(snapshot.interaction_type(), interaction);
        assert_eq!(snapshot.range_control_min(), minimum);
        assert_eq!(snapshot.range_control_max(), maximum);
        assert_eq!(snapshot.range_control_inc(), increment);
        assert_eq!(report.input_bytes(), output.bytes().len());
        assert_eq!(report.fields(), 1 + usize::from(minimum.is_some()) * 3);
    }
}

#[test]
fn control_cell_spec_unknown_group_is_raw_preserved_and_ranges_are_strict() {
    let output = canonical_control_cell_spec(
        SLIDER_INTERACTION_TYPE,
        Some(0.0),
        Some(10.0),
        Some(1.0),
        options(),
    )
    .expect("canonical slider");
    let mut source = output.bytes().to_vec();
    source.extend_from_slice(&[
        0xa3, 0x06, 0x08, 0x81, 0x00, 0xa4, 0x06, // balanced unknown group
    ]);
    let snapshot = decode_control_cell_spec(&source, options()).expect("unknown group");
    assert_eq!(snapshot.raw(), source.as_slice());

    let missing_range = canonical_control_cell_spec(
        SLIDER_INTERACTION_TYPE,
        Some(0.0),
        Some(10.0),
        Some(1.0),
        options(),
    )
    .expect("canonical slider")
    .bytes()
    .get(..18)
    .expect("range prefix")
    .to_vec();
    assert!(decode_control_cell_spec(&missing_range, options()).is_err());

    let mut checkbox_with_range =
        canonical_control_cell_spec(CHECKBOX_INTERACTION_TYPE, None, None, None, options())
            .expect("canonical checkbox")
            .bytes()
            .to_vec();
    checkbox_with_range.extend_from_slice(&[0x19, 0, 0, 0, 0, 0, 0, 0, 0]);
    assert!(decode_control_cell_spec(&checkbox_with_range, options()).is_err());
}

#[test]
fn prepared_control_cell_spec_replays_exactly_and_honors_typed_limits() {
    let prepared = prepare_control_cell_spec_write(
        STAR_RATING_INTERACTION_TYPE,
        Some(0.0),
        Some(5.0),
        Some(1.0),
        options(),
    )
    .expect("prepare star");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("exact star execute");
    assert_eq!(output.bytes().len(), requirements.output_bytes());
    assert_eq!(output.report().fields(), requirements.fields());
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_output_bytes(requirements.output_bytes() - 1)
            )
            .expect_err("output ceiling")
            .resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1)
            )
            .expect_err("field ceiling")
            .resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1)
            )
            .expect_err("work ceiling")
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    assert!(matches!(
        prepared
            .execute(RewriteExecutionLimits::exact(requirements).with_allocations(0))
            .expect_err("allocation ceiling")
            .resource_limit(),
        Some(DecodeLimit::Allocation { .. })
    ));
}

#[test]
fn control_format_preserves_full_display_fields_and_rejects_checkbox_extras() {
    let write = ControlFormatWrite::new(256)
        .with_decimal_places(3)
        .with_currency_code("USD")
        .with_negative_style(2)
        .with_show_thousands_separator(true)
        .with_use_accounting_style(false)
        .with_duration_style(4)
        .with_base(16)
        .with_base_places(2)
        .with_base_use_minus_sign(true)
        .with_fraction_accuracy(5)
        .with_suppress_date_format(false)
        .with_suppress_time_format(true)
        .with_date_time_format("yyyy-MM-dd")
        .with_duration_unit_largest(1)
        .with_duration_unit_smallest(2);
    let output = canonical_control_format_fields(write, options()).expect("format write");
    let (snapshot, report) =
        decode_control_format_with_report(output.bytes(), options()).expect("format read");
    assert_eq!(snapshot.format_type(), 256);
    assert_eq!(snapshot.decimal_places(), Some(3));
    assert_eq!(snapshot.currency_code(), Some("USD"));
    assert_eq!(snapshot.negative_style(), Some(2));
    assert_eq!(snapshot.show_thousands_separator(), Some(true));
    assert_eq!(snapshot.use_accounting_style(), Some(false));
    assert_eq!(snapshot.duration_style(), Some(4));
    assert_eq!(snapshot.base(), Some(16));
    assert_eq!(snapshot.base_places(), Some(2));
    assert_eq!(snapshot.base_use_minus_sign(), Some(true));
    assert_eq!(snapshot.fraction_accuracy(), Some(5));
    assert_eq!(snapshot.suppress_date_format(), Some(false));
    assert_eq!(snapshot.suppress_time_format(), Some(true));
    assert_eq!(snapshot.date_time_format(), Some("yyyy-MM-dd"));
    assert_eq!(snapshot.duration_unit_largest(), Some(1));
    assert_eq!(snapshot.duration_unit_smallest(), Some(2));
    assert_eq!(report.fields(), 16);
    assert_eq!(report.text_bytes(), 13);

    let mut invalid_checkbox = canonical_control_format(263, options())
        .expect("checkbox format")
        .bytes()
        .to_vec();
    invalid_checkbox.extend_from_slice(&[0x10, 0x01]);
    assert!(decode_control_format(&invalid_checkbox, options()).is_err());
}

#[test]
fn rewrite_output_debug_redacts_output_bytes() {
    let sentinel = [241_u8, 199, 233, 211, 157, 179, 251];
    let output = RewriteOutput {
        bytes: sentinel.to_vec(),
        report: DecodeReport {
            input_bytes: 0,
            output_bytes: sentinel.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            references: 0,
            items: 0,
            text_bytes: 0,
            allocations: 1,
            retained_bytes: sentinel.len(),
            scratch_bytes: 0,
        },
    };
    let rendered = format!("{output:?}");
    assert!(rendered.contains("output_bytes"));
    assert!(rendered.contains("report"));
    assert!(!rendered.contains("241, 199, 233, 211, 157, 179, 251"));
}

#[cfg(test)]
mod decimal_tests;
#[cfg(test)]
mod duration_tests;
