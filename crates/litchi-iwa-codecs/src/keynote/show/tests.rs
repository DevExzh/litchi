use buffa::Message as _;

use super::*;
use litchi_iwa_protos::{kn, tsp};

const NATIVE_SHOW: [u8; 80] = [
    0x12, 0x05, 0x08, 0xce, 0xe7, 0xa1, 0x01, 0x1a, 0x07, 0x12, 0x05, 0x08, 0xf5, 0xef, 0xa1, 0x01,
    0x22, 0x0a, 0x0d, 0x00, 0x00, 0xf0, 0x44, 0x15, 0x00, 0x00, 0x87, 0x44, 0x2a, 0x05, 0x08, 0xe4,
    0xf1, 0xa1, 0x01, 0x40, 0x00, 0x48, 0x00, 0x51, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x14, 0x40,
    0x59, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x40, 0x78, 0x00, 0x81, 0x01, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x20, 0x8c, 0x40, 0x8a, 0x01, 0x05, 0x08, 0xd5, 0xe7, 0xa1, 0x01, 0x90, 0x01, 0x00,
];

fn options(source: &[u8], max_slide_references: usize) -> DecodeOptions {
    DecodeOptions::new(source.len().max(1), max_slide_references, 8)
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        deprecated_type: Some(7),
        deprecated_is_external: Some(false),
    }
}

#[allow(
    deprecated,
    reason = "The regression intentionally exercises deprecated rootSlideNode presence."
)]
fn show(slides: &[u64]) -> kn::ShowArchive {
    kn::ShowArchive {
        ui_state: Some(reference(10)),
        theme: reference(11),
        slide_tree: kn::SlideTreeArchive {
            root_slide_node: Some(reference(12)),
            slides: slides.iter().copied().map(reference).collect(),
        },
        size: tsp::Size {
            width: 1920.0,
            height: 1080.0,
        },
        stylesheet: reference(13),
        slide_numbers_visible: Some(true),
        recording: Some(reference(14)),
        loop_presentation: Some(false),
        mode: Some(2),
        autoplay_transition_delay: Some(1.25),
        autoplay_build_delay: Some(0.75),
        idle_timer_active: Some(true),
        idle_timer_delay: Some(30.0),
        soundtrack: Some(reference(15)),
        automatically_plays_upon_open: Some(false),
        slide_list: Some(reference(16)),
    }
}

fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn push_overlong_varint(value: u64, output: &mut Vec<u8>) {
    let start = output.len();
    push_varint(value, output);
    if let Some(last) = output.last_mut() {
        *last |= 0x80;
    }
    output.push(0);
    debug_assert!(output.len() >= start + 2);
}

fn opaque_overlong_varint_field(field_number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_overlong_varint(u64::from(field_number) << 3, &mut output);
    push_overlong_varint(value, &mut output);
    output
}

fn opaque_overlong_length_delimited_field(field_number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    push_overlong_varint((u64::from(field_number) << 3) | 2, &mut output);
    push_overlong_varint(payload.len() as u64, &mut output);
    output.extend_from_slice(payload);
    output
}

fn varint_field(field_number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(u64::from(field_number) << 3, &mut output);
    push_varint(value, &mut output);
    output
}

fn fixed32_field(field_number: u32, value: f32) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint((u64::from(field_number) << 3) | 5, &mut output);
    output.extend_from_slice(&value.to_le_bytes());
    output
}

fn fixed64_field(field_number: u32, value: f64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint((u64::from(field_number) << 3) | 1, &mut output);
    output.extend_from_slice(&value.to_le_bytes());
    output
}

fn length_delimited_field(field_number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::with_capacity(payload.len() + 8);
    push_varint((u64::from(field_number) << 3) | 2, &mut output);
    push_varint(payload.len() as u64, &mut output);
    output.extend_from_slice(payload);
    output
}

fn minimal_show(slides: &[u64]) -> Vec<u8> {
    let mut tree = Vec::new();
    for identifier in slides {
        tree.extend(length_delimited_field(
            SLIDE_TREE_SLIDES_FIELD,
            &varint_field(REFERENCE_IDENTIFIER_FIELD, *identifier),
        ));
    }
    minimal_show_with_tree(&tree)
}

fn minimal_show_with_tree(tree: &[u8]) -> Vec<u8> {
    let mut source = length_delimited_field(
        SHOW_THEME_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 1),
    );
    source.extend(length_delimited_field(SHOW_SLIDE_TREE_FIELD, tree));
    let mut size = fixed32_field(SIZE_WIDTH_FIELD, 1024.0);
    size.extend(fixed32_field(SIZE_HEIGHT_FIELD, 768.0));
    source.extend(length_delimited_field(SHOW_SIZE_FIELD, &size));
    source.extend(length_delimited_field(
        SHOW_STYLESHEET_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 2),
    ));
    source
}

fn assert_error<T>(result: Result<T, DecodeError>) -> DecodeError {
    match result {
        Err(error) => error,
        Ok(_) => panic!("malformed Keynote show unexpectedly decoded"),
    }
}

#[test]
fn canonical_native_show_matches_projection() -> Result<(), Box<dyn std::error::Error>> {
    let expected = show(&[30, 10, 20]);
    let source = expected.encode_to_vec();
    let native = kn::ShowArchive::decode_from_slice(source.as_slice())?;
    let snapshot = decode_show(&source, options(&source, 3))?;
    let (references, report) = decode_references_with_report(&source, options(&source, 3))?;
    let settings_only = decode_settings(&source, options(&source, 3))?;

    assert_eq!(
        snapshot.slide_node_identifiers(),
        native
            .slide_tree
            .slides
            .iter()
            .map(|reference| reference.identifier)
            .collect::<Vec<_>>()
    );
    assert_eq!(snapshot.theme_identifier(), native.theme.identifier);
    assert_eq!(references.theme_identifier(), native.theme.identifier);
    assert_eq!(
        references.stylesheet_identifier(),
        native.stylesheet.identifier
    );
    assert_eq!(
        references.ui_state_identifier(),
        native.ui_state.map(|reference| reference.identifier)
    );
    assert_eq!(
        references.recording_identifier(),
        native.recording.map(|reference| reference.identifier)
    );
    assert!(report.fields() > 0);
    assert!(report.work_bytes() >= source.len());
    assert!(report.max_depth() >= 1);
    assert_eq!(report.allocations(), 0);
    assert_eq!(decode_references(&source, options(&source, 3))?, references);
    assert_eq!(
        snapshot.size().width().to_bits(),
        native.size.width.to_bits()
    );
    assert_eq!(
        snapshot.size().height().to_bits(),
        native.size.height.to_bits()
    );
    assert_eq!(settings_only.size(), snapshot.size());
    assert_eq!(settings_only.raw_settings(), snapshot.raw_settings());
    let settings = snapshot.raw_settings();
    assert_eq!(
        settings.slide_numbers_visible(),
        native.slide_numbers_visible
    );
    assert_eq!(settings.loop_presentation(), native.loop_presentation);
    assert_eq!(settings.mode_raw(), native.mode);
    assert_eq!(
        settings.autoplay_transition_delay().map(f64::to_bits),
        native.autoplay_transition_delay.map(f64::to_bits)
    );
    assert_eq!(
        settings.autoplay_build_delay().map(f64::to_bits),
        native.autoplay_build_delay.map(f64::to_bits)
    );
    assert_eq!(settings.idle_timer_active(), native.idle_timer_active);
    assert_eq!(
        settings.idle_timer_delay().map(f64::to_bits),
        native.idle_timer_delay.map(f64::to_bits)
    );
    assert_eq!(
        settings.automatically_plays_upon_open(),
        native.automatically_plays_upon_open
    );
    assert!(snapshot.has_deprecated_root_slide_node());
    assert!(snapshot.has_slide_list());
    Ok(())
}

#[test]
fn references_report_replays_exact_field_and_work_limits() -> Result<(), Box<dyn std::error::Error>>
{
    let source = show(&[30, 10, 20]).encode_to_vec();
    let generous = options(&source, 3);
    let (expected, report) = decode_references_with_report(&source, generous)?;
    assert!(report.fields() > 0);
    assert!(report.work_bytes() > 0);
    assert!(report.max_depth() > 0);
    assert_eq!(report.allocations(), 0);

    let exact = generous
        .with_max_fields(report.fields())
        .with_max_work_bytes(report.work_bytes());
    let (replayed, replayed_report) = decode_references_with_report(&source, exact)?;
    assert_eq!(replayed, expected);
    assert_eq!(replayed_report, report);

    let fields = assert_error(decode_references_with_report(
        &source,
        exact.with_max_fields(report.fields() - 1),
    ));
    assert_eq!(
        fields.field_limit_values(),
        Some((report.fields(), report.fields() - 1))
    );

    let work = assert_error(decode_references_with_report(
        &source,
        exact.with_max_work_bytes(report.work_bytes() - 1),
    ));
    assert_eq!(
        work.work_limit_values(),
        Some((report.work_bytes(), report.work_bytes() - 1))
    );
    Ok(())
}

#[test]
fn selected_slide_reference_borrows_only_the_requested_nested_payload()
-> Result<(), Box<dyn std::error::Error>> {
    let source = show(&[30, 10, 20]).encode_to_vec();
    let selected = decode_slide_reference_at(&source, 1, options(&source, 3))?
        .ok_or("selected slide reference is unexpectedly absent")?;

    assert_eq!(selected.identifier(), 10);
    assert_eq!(selected.deprecated_type(), Some(7));
    assert_eq!(selected.deprecated_is_external(), Some(false));
    let mut expected_raw = varint_field(REFERENCE_IDENTIFIER_FIELD, 10);
    expected_raw.extend(varint_field(REFERENCE_DEPRECATED_TYPE_FIELD, 7));
    expected_raw.extend(varint_field(REFERENCE_DEPRECATED_EXTERNAL_FIELD, 0));
    assert_eq!(selected.raw(), expected_raw);
    let source_start = source.as_ptr() as usize;
    let source_end = source_start + source.len();
    let selected_start = selected.raw().as_ptr() as usize;
    let selected_end = selected_start + selected.raw().len();
    assert!(selected_start >= source_start && selected_end <= source_end);
    Ok(())
}

#[test]
fn selected_slide_reference_rejects_malformed_unselected_reference()
-> Result<(), Box<dyn std::error::Error>> {
    let malformed_unselected = [
        varint_field(REFERENCE_IDENTIFIER_FIELD, 1),
        varint_field(REFERENCE_IDENTIFIER_FIELD, 2),
    ]
    .concat();
    let mut tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &malformed_unselected);
    tree.extend(length_delimited_field(
        SLIDE_TREE_SLIDES_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 7),
    ));
    let source = minimal_show_with_tree(&tree);
    let error = assert_error(decode_slide_reference_at(&source, 1, options(&source, 2)));
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
    Ok(())
}

#[test]
fn selected_slide_reference_rejects_malformed_known_show_setting()
-> Result<(), Box<dyn std::error::Error>> {
    let mut source = minimal_show(&[7]);
    source.extend(varint_field(SHOW_SLIDE_NUMBERS_VISIBLE_FIELD, 2));
    let error = assert_error(decode_slide_reference_at(&source, 0, options(&source, 1)));
    assert_eq!(
        error.noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
    Ok(())
}

#[test]
fn selected_slide_reference_rejects_malformed_selected_payload() {
    let mut malformed = varint_field(REFERENCE_IDENTIFIER_FIELD, 1);
    malformed.extend(varint_field(REFERENCE_IDENTIFIER_FIELD, 2));
    let tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &malformed);
    let source = minimal_show_with_tree(&tree);
    let error = assert_error(decode_slide_reference_at(&source, 0, options(&source, 1)));
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn selected_slide_reference_reports_absent_position_without_materializing_ids()
-> Result<(), Box<dyn std::error::Error>> {
    let source = minimal_show(&[1, 2]);
    assert!(decode_slide_reference_at(&source, 2, options(&source, 2))?.is_none());
    Ok(())
}

#[test]
fn native_show_oracle_preserves_exact_scalars_and_order() -> Result<(), Box<dyn std::error::Error>>
{
    let snapshot = decode_show(&NATIVE_SHOW, options(&NATIVE_SHOW, 1))?;
    let native = kn::ShowArchive::decode_from_slice(NATIVE_SHOW.as_slice())?;
    assert_eq!(snapshot.slide_node_identifiers(), [2_652_149]);
    assert_eq!(
        native.soundtrack.map(|reference| reference.identifier),
        Some(2_651_093)
    );
    assert_eq!(snapshot.size().width().to_bits(), 0x44f0_0000);
    assert_eq!(snapshot.size().height().to_bits(), 0x4487_0000);
    let settings = snapshot.raw_settings();
    assert_eq!(settings.loop_presentation(), Some(false));
    assert_eq!(settings.mode_raw(), Some(0));
    assert_eq!(
        settings.autoplay_transition_delay().map(f64::to_bits),
        Some(5.0f64.to_bits())
    );
    assert_eq!(
        settings.autoplay_build_delay().map(f64::to_bits),
        Some(2.0f64.to_bits())
    );
    assert_eq!(settings.idle_timer_active(), Some(false));
    assert_eq!(
        settings.idle_timer_delay().map(f64::to_bits),
        Some(900.0f64.to_bits())
    );
    assert_eq!(settings.automatically_plays_upon_open(), Some(false));
    assert!(!snapshot.has_deprecated_root_slide_node());
    assert!(!snapshot.has_slide_list());
    Ok(())
}

#[test]
fn equal_and_zero_slide_identifiers_remain_schema_faithful()
-> Result<(), Box<dyn std::error::Error>> {
    let source = minimal_show(&[0, 7, 7]);
    assert_eq!(
        decode_show(&source, options(&source, 3))?.slide_node_identifiers(),
        [0, 7, 7]
    );
    Ok(())
}

#[test]
fn canonical_negative_int32_values_are_accepted() -> Result<(), Box<dyn std::error::Error>> {
    for (encoded, expected) in [(u64::MAX, -1), (MIN_SIGN_EXTENDED_INT32, i32::MIN)] {
        let mut source = minimal_show(&[]);
        source.extend(varint_field(SHOW_MODE_FIELD, encoded));
        assert_eq!(
            decode_show(&source, options(&source, 0))?
                .raw_settings()
                .mode_raw(),
            Some(expected)
        );
    }

    let mut slide_reference = varint_field(REFERENCE_IDENTIFIER_FIELD, 4);
    slide_reference.extend(varint_field(REFERENCE_DEPRECATED_TYPE_FIELD, u64::MAX));
    let tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &slide_reference);
    let source = minimal_show_with_tree(&tree);
    assert_eq!(
        decode_show(&source, options(&source, 1))?.slide_node_identifiers(),
        [4]
    );
    Ok(())
}

#[test]
fn topology_flags_are_content_free_and_force_references() {
    let flat = minimal_show(&[4, 5]);
    let flat_snapshot = decode_show(&flat, options(&flat, 2)).unwrap_or_else(|error| {
        panic!("flat topology must decode: {error}");
    });
    assert!(!flat_snapshot.has_deprecated_root_slide_node());
    assert!(!flat_snapshot.has_slide_list());

    let invalid_root = length_delimited_field(SLIDE_TREE_ROOT_FIELD, &[]);
    let invalid_root_show = minimal_show_with_tree(&invalid_root);
    let root_error = assert_error(decode_show(
        &invalid_root_show,
        options(&invalid_root_show, 0),
    ));
    assert_eq!(
        root_error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let mut invalid_list = minimal_show(&[]);
    invalid_list.extend(length_delimited_field(SHOW_SLIDE_LIST_FIELD, &[]));
    let list_error = assert_error(decode_show(&invalid_list, options(&invalid_list, 0)));
    assert_eq!(
        list_error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn slide_reference_limit_is_inclusive_and_typed() -> Result<(), Box<dyn std::error::Error>> {
    let source = minimal_show(&[1, 2, 3]);
    assert_eq!(
        decode_show(&source, options(&source, 3))?.slide_node_identifiers(),
        [1, 2, 3]
    );
    let error = assert_error(decode_show(&source, options(&source, 2)));
    assert_eq!(error.slide_reference_limit_values(), Some((3, 2)));
    Ok(())
}

#[test]
fn every_known_singular_scope_rejects_duplicates() {
    for (field_number, field_name, payload) in [
        (
            SHOW_THEME_FIELD,
            "KN.ShowArchive.theme",
            varint_field(REFERENCE_IDENTIFIER_FIELD, 9),
        ),
        (
            SHOW_SLIDE_TREE_FIELD,
            "KN.ShowArchive.slideTree",
            Vec::new(),
        ),
        (SHOW_SIZE_FIELD, "KN.ShowArchive.size", {
            let mut value = fixed32_field(SIZE_WIDTH_FIELD, 1.0);
            value.extend(fixed32_field(SIZE_HEIGHT_FIELD, 1.0));
            value
        }),
        (
            SHOW_STYLESHEET_FIELD,
            "KN.ShowArchive.stylesheet",
            varint_field(REFERENCE_IDENTIFIER_FIELD, 9),
        ),
    ] {
        let mut duplicate = minimal_show(&[]);
        duplicate.extend(length_delimited_field(field_number, &payload));
        let error = assert_error(decode_show(&duplicate, options(&duplicate, 0)));
        assert_eq!(error.duplicate_singular_field(), Some(field_name));
    }

    let mut duplicate_setting = minimal_show(&[]);
    duplicate_setting.extend(varint_field(SHOW_LOOP_PRESENTATION_FIELD, 0));
    duplicate_setting.extend(varint_field(SHOW_LOOP_PRESENTATION_FIELD, 1));
    let setting_error = assert_error(decode_show(
        &duplicate_setting,
        options(&duplicate_setting, 0),
    ));
    assert_eq!(
        setting_error.duplicate_singular_field(),
        Some("KN.ShowArchive.loop_presentation")
    );

    let reference_payload = varint_field(REFERENCE_IDENTIFIER_FIELD, 9);
    for (field_name, encoded_field) in [
        (
            "KN.ShowArchive.uiState",
            length_delimited_field(SHOW_UI_STATE_FIELD, &reference_payload),
        ),
        (
            "KN.ShowArchive.slideNumbersVisible",
            varint_field(SHOW_SLIDE_NUMBERS_VISIBLE_FIELD, 1),
        ),
        (
            "KN.ShowArchive.recording",
            length_delimited_field(SHOW_RECORDING_FIELD, &reference_payload),
        ),
        ("KN.ShowArchive.mode", varint_field(SHOW_MODE_FIELD, 0)),
        (
            "KN.ShowArchive.autoplay_transition_delay",
            fixed64_field(SHOW_AUTOPLAY_TRANSITION_DELAY_FIELD, 5.0),
        ),
        (
            "KN.ShowArchive.autoplay_build_delay",
            fixed64_field(SHOW_AUTOPLAY_BUILD_DELAY_FIELD, 2.0),
        ),
        (
            "KN.ShowArchive.idle_timer_active",
            varint_field(SHOW_IDLE_TIMER_ACTIVE_FIELD, 0),
        ),
        (
            "KN.ShowArchive.idle_timer_delay",
            fixed64_field(SHOW_IDLE_TIMER_DELAY_FIELD, 900.0),
        ),
        (
            "KN.ShowArchive.soundtrack",
            length_delimited_field(SHOW_SOUNDTRACK_FIELD, &reference_payload),
        ),
        (
            "KN.ShowArchive.automatically_plays_upon_open",
            varint_field(SHOW_AUTOMATICALLY_PLAYS_UPON_OPEN_FIELD, 0),
        ),
        (
            "KN.ShowArchive.slideList",
            length_delimited_field(SHOW_SLIDE_LIST_FIELD, &reference_payload),
        ),
    ] {
        let mut duplicate = minimal_show(&[]);
        duplicate.extend_from_slice(&encoded_field);
        duplicate.extend_from_slice(&encoded_field);
        let error = assert_error(decode_show(&duplicate, options(&duplicate, 0)));
        assert_eq!(error.duplicate_singular_field(), Some(field_name));
    }

    let mut duplicate_identifier = varint_field(REFERENCE_IDENTIFIER_FIELD, 1);
    duplicate_identifier.extend(varint_field(REFERENCE_IDENTIFIER_FIELD, 2));
    let tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &duplicate_identifier);
    let duplicate_reference_show = minimal_show_with_tree(&tree);
    let reference_error = assert_error(decode_show(
        &duplicate_reference_show,
        options(&duplicate_reference_show, 1),
    ));
    assert_eq!(
        reference_error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );

    for (field_number, field_name, value) in [
        (
            REFERENCE_DEPRECATED_TYPE_FIELD,
            "TSP.Reference.deprecated_type",
            1,
        ),
        (
            REFERENCE_DEPRECATED_EXTERNAL_FIELD,
            "TSP.Reference.deprecated_is_external",
            0,
        ),
    ] {
        let mut duplicate_nested = varint_field(REFERENCE_IDENTIFIER_FIELD, 1);
        duplicate_nested.extend(varint_field(field_number, value));
        duplicate_nested.extend(varint_field(field_number, value));
        let nested_tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &duplicate_nested);
        let nested_show = minimal_show_with_tree(&nested_tree);
        let nested_error = assert_error(decode_show(&nested_show, options(&nested_show, 1)));
        assert_eq!(nested_error.duplicate_singular_field(), Some(field_name));
    }

    let mut duplicate_size = fixed32_field(SIZE_WIDTH_FIELD, 1.0);
    duplicate_size.extend(fixed32_field(SIZE_WIDTH_FIELD, 2.0));
    duplicate_size.extend(fixed32_field(SIZE_HEIGHT_FIELD, 3.0));
    let mut duplicate_size_show = length_delimited_field(
        SHOW_THEME_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 1),
    );
    duplicate_size_show.extend(length_delimited_field(SHOW_SLIDE_TREE_FIELD, &[]));
    duplicate_size_show.extend(length_delimited_field(SHOW_SIZE_FIELD, &duplicate_size));
    duplicate_size_show.extend(length_delimited_field(
        SHOW_STYLESHEET_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 2),
    ));
    let size_error = assert_error(decode_show(
        &duplicate_size_show,
        options(&duplicate_size_show, 0),
    ));
    assert_eq!(
        size_error.duplicate_singular_field(),
        Some("TSP.Size.width")
    );

    let root_reference = varint_field(REFERENCE_IDENTIFIER_FIELD, 3);
    let mut duplicate_root = length_delimited_field(SLIDE_TREE_ROOT_FIELD, &root_reference);
    duplicate_root.extend(length_delimited_field(
        SLIDE_TREE_ROOT_FIELD,
        &root_reference,
    ));
    let duplicate_root_show = minimal_show_with_tree(&duplicate_root);
    let root_error = assert_error(decode_show(
        &duplicate_root_show,
        options(&duplicate_root_show, 0),
    ));
    assert_eq!(
        root_error.duplicate_singular_field(),
        Some("KN.SlideTreeArchive.rootSlideNode")
    );
}

#[test]
fn strict_preflight_rejects_noncanonical_known_wire() {
    let mut bad_bool = minimal_show(&[]);
    bad_bool.extend(varint_field(SHOW_LOOP_PRESENTATION_FIELD, 2));
    let bool_error = assert_error(decode_show(&bad_bool, options(&bad_bool, 0)));
    assert_eq!(
        bool_error.noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );

    let mut bad_int32 = minimal_show(&[]);
    bad_int32.extend(varint_field(SHOW_MODE_FIELD, 0xffff_ffff));
    let int32_error = assert_error(decode_show(&bad_int32, options(&bad_int32, 0)));
    assert_eq!(
        int32_error.noncanonical_reason(),
        Some("int32 scalar is not a sign-extended 32-bit value")
    );

    let canonical = minimal_show(&[]);
    let mut overlong_key = Vec::with_capacity(canonical.len() + 1);
    overlong_key.extend([0x92, 0x00]);
    overlong_key.extend_from_slice(&canonical[1..]);
    let key_error = assert_error(decode_show(
        &overlong_key,
        DecodeOptions::new(overlong_key.len(), 0, 8),
    ));
    assert_eq!(key_error.noncanonical_reason(), Some("protobuf field key"));

    let mut overlong_length = Vec::with_capacity(canonical.len() + 1);
    overlong_length.push(canonical[0]);
    overlong_length.extend([canonical[1] | 0x80, 0x00]);
    overlong_length.extend_from_slice(&canonical[2..]);
    let length_error = assert_error(decode_show(
        &overlong_length,
        DecodeOptions::new(overlong_length.len(), 0, 8),
    ));
    assert_eq!(
        length_error.noncanonical_reason(),
        Some("length-delimited size")
    );

    let overlong_identifier = [0x08, 0x81, 0x00];
    let overlong_tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &overlong_identifier);
    let overlong_reference_show = minimal_show_with_tree(&overlong_tree);
    let value_error = assert_error(decode_show(
        &overlong_reference_show,
        options(&overlong_reference_show, 1),
    ));
    assert_eq!(
        value_error.noncanonical_reason(),
        Some("protobuf varint value")
    );
}

#[test]
fn opaque_unknown_fields_keep_permissive_framing_in_every_known_scope()
-> Result<(), Box<dyn std::error::Error>> {
    let unknown_varint = opaque_overlong_varint_field(100, 1);
    let unknown_bytes = opaque_overlong_length_delimited_field(101, b"opaque");

    let mut show_unknown = minimal_show(&[9]);
    show_unknown.extend_from_slice(&unknown_varint);
    show_unknown.extend_from_slice(&unknown_bytes);
    let show_snapshot = decode_show(&show_unknown, options(&show_unknown, 1))?;
    assert_eq!(show_snapshot.slide_node_identifiers(), [9]);
    assert_eq!(show_snapshot.theme_identifier(), 1);

    let mut reference = varint_field(REFERENCE_IDENTIFIER_FIELD, 7);
    reference.extend_from_slice(&unknown_varint);
    reference.extend_from_slice(&unknown_bytes);
    let mut tree = length_delimited_field(SLIDE_TREE_SLIDES_FIELD, &reference);
    tree.extend_from_slice(&unknown_varint);
    tree.extend_from_slice(&unknown_bytes);

    let mut size = fixed32_field(SIZE_WIDTH_FIELD, 1024.0);
    size.extend(fixed32_field(SIZE_HEIGHT_FIELD, 768.0));
    size.extend_from_slice(&unknown_varint);
    size.extend_from_slice(&unknown_bytes);
    let mut nested_unknown = length_delimited_field(
        SHOW_THEME_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 1),
    );
    nested_unknown.extend(length_delimited_field(SHOW_SLIDE_TREE_FIELD, &tree));
    nested_unknown.extend(length_delimited_field(SHOW_SIZE_FIELD, &size));
    nested_unknown.extend(length_delimited_field(
        SHOW_STYLESHEET_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 2),
    ));
    assert_eq!(
        decode_show(&nested_unknown, options(&nested_unknown, 1))?.slide_node_identifiers(),
        [7]
    );
    Ok(())
}

#[test]
fn wide_slide_tree_streams_in_source_order_after_bounded_preflight()
-> Result<(), Box<dyn std::error::Error>> {
    const SLIDES: usize = 4_096;

    let identifiers = (1..=SLIDES)
        .map(u64::try_from)
        .collect::<Result<Vec<_>, _>>()?;
    let source = minimal_show(&identifiers);
    let settings = decode_settings(&source, options(&source, SLIDES))?;
    assert_eq!(settings.size().width().to_bits(), 1_024.0_f32.to_bits());
    assert_eq!(settings.size().height().to_bits(), 768.0_f32.to_bits());
    let snapshot = decode_show(&source, options(&source, SLIDES))?;
    assert_eq!(snapshot.theme_identifier(), 1);
    assert_eq!(snapshot.slide_node_identifiers(), identifiers);
    assert_eq!(
        assert_error(decode_settings(&source, options(&source, SLIDES - 1)))
            .slide_reference_limit_values(),
        Some((SLIDES, SLIDES - 1))
    );
    Ok(())
}

#[test]
fn required_nested_fields_and_projected_wire_types_are_enforced() {
    let empty_error = assert_error(decode_show(&[], DecodeOptions::new(1, 0, 8)));
    assert_eq!(
        empty_error.missing_required_field(),
        Some("KN.ShowArchive.theme")
    );

    let mut size_missing_height = length_delimited_field(
        SHOW_THEME_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 1),
    );
    size_missing_height.extend(length_delimited_field(SHOW_SLIDE_TREE_FIELD, &[]));
    size_missing_height.extend(length_delimited_field(
        SHOW_SIZE_FIELD,
        &fixed32_field(SIZE_WIDTH_FIELD, 1.0),
    ));
    size_missing_height.extend(length_delimited_field(
        SHOW_STYLESHEET_FIELD,
        &varint_field(REFERENCE_IDENTIFIER_FIELD, 2),
    ));
    let size_error = assert_error(decode_show(
        &size_missing_height,
        options(&size_missing_height, 0),
    ));
    assert_eq!(size_error.missing_required_field(), Some("TSP.Size.height"));

    let mut scalar = minimal_show(&[]);
    scalar.extend(length_delimited_field(
        SHOW_SLIDE_NUMBERS_VISIBLE_FIELD,
        &[],
    ));
    assert!(decode_show(&scalar, options(&scalar, 0)).is_err());

    let malformed_tree = varint_field(SLIDE_TREE_SLIDES_FIELD, 1);
    let slide = minimal_show_with_tree(&malformed_tree);
    assert!(decode_show(&slide, options(&slide, 1)).is_err());

    let mut reference = minimal_show(&[]);
    reference.extend(length_delimited_field(
        SHOW_RECORDING_FIELD,
        &length_delimited_field(REFERENCE_IDENTIFIER_FIELD, &[]),
    ));
    assert!(decode_show(&reference, options(&reference, 0)).is_err());
}

#[test]
fn finite_message_and_recursion_limits_are_enforced() {
    let source = minimal_show(&[1]);
    assert!(decode_show(&source, DecodeOptions::new(source.len() - 1, 1, 8)).is_err());
    assert!(decode_show(&source, DecodeOptions::new(source.len(), 1, 1)).is_err());
    assert!(decode_show(&source, DecodeOptions::new(usize::MAX, 1, 8)).is_err());
    assert!(decode_show(&source, DecodeOptions::new(source.len(), 1, 65)).is_err());
}

#[test]
fn exact_full_show_resource_boundaries_are_typed_and_inclusive()
-> Result<(), Box<dyn std::error::Error>> {
    const EXACT_FIELDS: usize = 12;
    const EXACT_WORK: usize = 94;

    let source = minimal_show(&[7]);
    assert_eq!(source.len(), 26);
    let exact = DecodeOptions::new(source.len(), 1, 3)
        .with_max_fields(EXACT_FIELDS)
        .with_max_work_bytes(EXACT_WORK);
    assert_eq!(decode_show(&source, exact)?.slide_node_identifiers(), [7]);

    let bytes = assert_error(decode_show(
        &source,
        DecodeOptions::new(source.len() - 1, 1, 3)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK),
    ));
    assert_eq!(
        bytes.wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );

    let fields = assert_error(decode_show(
        &source,
        DecodeOptions::new(source.len(), 1, 3)
            .with_max_fields(EXACT_FIELDS - 1)
            .with_max_work_bytes(EXACT_WORK),
    ));
    assert_eq!(
        fields.field_limit_values(),
        Some((EXACT_FIELDS, EXACT_FIELDS - 1))
    );

    let work = assert_error(decode_show(
        &source,
        DecodeOptions::new(source.len(), 1, 3)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK - 1),
    ));
    assert_eq!(work.work_limit_values(), Some((EXACT_WORK, EXACT_WORK - 1)));

    let nesting = assert_error(decode_show(
        &source,
        DecodeOptions::new(source.len(), 1, 2)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK),
    ));
    assert_eq!(
        nesting.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 3,
            maximum: 2,
        })
    );
    Ok(())
}

#[test]
fn settings_only_has_an_exact_smaller_aggregate_budget() -> Result<(), Box<dyn std::error::Error>> {
    const EXACT_FIELDS: usize = 10;
    const EXACT_WORK: usize = 86;

    let source = minimal_show(&[7]);
    let exact = DecodeOptions::new(source.len(), 1, 3)
        .with_max_fields(EXACT_FIELDS)
        .with_max_work_bytes(EXACT_WORK);
    assert_eq!(
        decode_settings(&source, exact)?.size().width().to_bits(),
        1024.0f32.to_bits()
    );

    let fields = assert_error(decode_settings(
        &source,
        DecodeOptions::new(source.len(), 1, 3)
            .with_max_fields(EXACT_FIELDS - 1)
            .with_max_work_bytes(EXACT_WORK),
    ));
    assert_eq!(
        fields.field_limit_values(),
        Some((EXACT_FIELDS, EXACT_FIELDS - 1))
    );

    let work = assert_error(decode_settings(
        &source,
        DecodeOptions::new(source.len(), 1, 3)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK - 1),
    ));
    assert_eq!(work.work_limit_values(), Some((EXACT_WORK, EXACT_WORK - 1)));
    Ok(())
}

#[test]
fn invalid_resource_profiles_and_structural_wire_adversaries_are_typed() {
    let source = minimal_show(&[]);
    for (configured, expected) in [(0, 0), (65, 65)] {
        let error = assert_error(decode_settings(
            &source,
            DecodeOptions::new(source.len(), 0, configured),
        ));
        assert_eq!(
            error.wire_resource_limit(),
            Some(WireResourceLimit::Nesting {
                observed: expected,
                maximum: 64,
            })
        );
    }

    let malformed: [&[u8]; 8] = [
        &[0x80],
        &[0x00],
        &[0x0f],
        &[0x1a, 0x02, 0x12],
        &[0x0b],
        &[0x0c],
        &[0x12, 0x01, 0x80],
        &[
            0x08, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x02,
        ],
    ];
    for bytes in malformed {
        assert!(decode_settings(bytes, DecodeOptions::new(bytes.len().max(1), 0, 8),).is_err());
    }
}

#[test]
fn large_opaque_unknown_field_is_not_retained_or_projected()
-> Result<(), Box<dyn std::error::Error>> {
    let mut source = minimal_show(&[9]);
    source.extend(length_delimited_field(100, &vec![0xa5; 256 * 1024]));
    let snapshot = decode_show(&source, options(&source, 1))?;
    assert_eq!(snapshot.slide_node_identifiers(), [9]);
    Ok(())
}
