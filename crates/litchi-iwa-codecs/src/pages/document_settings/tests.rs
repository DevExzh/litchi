use super::*;
use buffa::Message as _;
fn options(root: &[u8], settings: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        root.len() + settings.len(),
        64,
        (root.len() + settings.len()) * 4,
        4,
    )
}
fn fixture() -> (Vec<u8>, Vec<u8>) {
    let root = litchi_iwa_protos::tp::DocumentArchive {
        super_: litchi_iwa_protos::tsa::DocumentArchive::default(),
        settings: Some(litchi_iwa_protos::tsp::Reference {
            identifier: 7,
            deprecated_type: Some(-2),
            deprecated_is_external: Some(false),
        }),
        ..Default::default()
    }
    .encode_to_vec();
    let settings = litchi_iwa_protos::tp::SettingsArchive {
        body: Some(false),
        headers: Some(true),
        footers: Some(false),
        hyphenation: Some(true),
        use_ligatures: Some(false),
        facing_pages: Some(true),
        footnote_kind: Some(-1),
        footnote_format: Some(2),
        footnote_numbering: Some(-3),
        footnote_gap: Some(4),
        ..Default::default()
    }
    .encode_to_vec();
    (root, settings)
}
#[test]
fn native_parity_and_root_only() -> Result<(), Box<dyn std::error::Error>> {
    let (root, settings) = fixture();
    let o = options(&root, &settings);
    let r = decode_document_settings_reference(&root, o)?;
    assert_eq!(r.identifier().get(), 7);
    assert_eq!(r.deprecated_type(), Some(-2));
    let x = decode_document_settings(&root, &settings, o)?;
    assert_eq!(x.settings_reference(), r);
    assert_eq!(x.document_options().facing_pages(), Some(true));
    assert_eq!(x.document_options().body(), Some(false));
    assert_eq!(x.footnote_kind(), Some(-1));
    assert_eq!(x.footnote_gap(), Some(4));
    Ok(())
}
#[test]
fn rejects_root_reference_and_scalar_violations() {
    let (root, settings) = fixture();
    let o = options(&root, &settings);
    let duplicate = [0x7a, 0, 0x3a, 2, 8, 1, 0x3a, 2, 8, 2];
    assert_eq!(
        decode_document_settings_reference(&duplicate, DecodeOptions::new(10, 10, 40, 4))
            .expect_err("duplicate")
            .duplicate_singular_field(),
        Some("TP.DocumentArchive.settings")
    );
    let external = [0x7a, 0, 0x3a, 4, 8, 1, 0x18, 1];
    assert_eq!(
        decode_document_settings_reference(&external, DecodeOptions::new(8, 8, 32, 4))
            .expect_err("external")
            .noncanonical_reason(),
        Some("settings reference must be local")
    );
    let bad_bool = [0x08, 2];
    assert_eq!(
        decode_document_settings(
            &root,
            &bad_bool,
            DecodeOptions::new(root.len() + 2, 64, (root.len() + 2) * 4, 4)
        )
        .expect_err("bool")
        .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
    let bad_i32 = [0xf0, 1, 0x80, 0x80, 0x80, 0x80, 0x08];
    assert_eq!(
        decode_document_settings(
            &root,
            &bad_i32,
            DecodeOptions::new(
                root.len() + bad_i32.len(),
                64,
                (root.len() + bad_i32.len()) * 4,
                4
            )
        )
        .expect_err("i32")
        .noncanonical_reason(),
        Some("int32 scalar is not sign-extended")
    );
    let _ = o;
}
#[test]
fn rejects_required_duplicate_and_wrong_wire_envelopes() {
    let missing_super = [0x3a, 2, 8, 1];
    assert_eq!(
        decode_document_settings_reference(
            &missing_super,
            DecodeOptions::new(missing_super.len(), 8, 16, 4)
        )
        .expect_err("super")
        .missing_required_field(),
        Some("TP.DocumentArchive.super")
    );
    let zero_identifier = [0x7a, 0, 0x3a, 2, 8, 0];
    assert_eq!(
        decode_document_settings_reference(
            &zero_identifier,
            DecodeOptions::new(zero_identifier.len(), 8, 32, 4)
        )
        .expect_err("zero identifier")
        .noncanonical_reason(),
        Some("reference identifier is zero")
    );
    let wrong_wire_reference = [0x7a, 0, 0x38, 1];
    assert!(
        decode_document_settings_reference(
            &wrong_wire_reference,
            DecodeOptions::new(wrong_wire_reference.len(), 8, 16, 4)
        )
        .is_err()
    );

    let root = [0x7a, 0, 0x3a, 2, 8, 1];
    let duplicate_bool = [0x08, 0, 0x08, 1];
    assert_eq!(
        decode_document_settings(
            &root,
            &duplicate_bool,
            DecodeOptions::new(root.len() + duplicate_bool.len(), 16, 32, 4)
        )
        .expect_err("duplicate bool")
        .duplicate_singular_field(),
        Some("TP.SettingsArchive.body")
    );
    let wrong_wire_bool = [0x0d, 0, 0, 0, 0];
    let wrong_wire_int32 = [0xf5, 0x01, 0, 0, 0, 0];
    for settings in [wrong_wire_bool.as_slice(), wrong_wire_int32.as_slice()] {
        assert!(
            decode_document_settings(
                &root,
                settings,
                DecodeOptions::new(root.len() + settings.len(), 16, 64, 4)
            )
            .is_err()
        );
    }
}
#[test]
fn aggregate_limits_are_exact() {
    let (root, settings) = fixture();
    let n = root.len() + settings.len();
    let baseline = DecodeOptions::new(n, 64, usize::MAX, 4);
    let mut budget = Budget::new(baseline);
    let _ = preflight_root(&root, baseline, &mut budget).expect("root preflight");
    let _ = preflight_settings(&settings, baseline, &mut budget).expect("settings preflight");
    let work = budget.work;
    assert!(decode_document_settings(&root, &settings, DecodeOptions::new(n, 64, work, 4)).is_ok());
    assert_eq!(
        decode_document_settings(&root, &settings, DecodeOptions::new(n - 1, 64, work, 4))
            .expect_err("bytes")
            .wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: n,
            maximum: n - 1
        })
    );
    assert_eq!(
        decode_document_settings(&root, &settings, DecodeOptions::new(n, 0, work, 4))
            .expect_err("fields")
            .field_limit_values(),
        Some((1, 0))
    );
    assert_eq!(
        decode_document_settings(&root, &settings, DecodeOptions::new(n, 64, work - 1, 4))
            .expect_err("work")
            .work_limit_values(),
        Some((work, work - 1))
    );
    assert_eq!(
        decode_document_settings(&root, &settings, DecodeOptions::new(n, 64, work, 1))
            .expect_err("nesting")
            .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1
        })
    );
}
