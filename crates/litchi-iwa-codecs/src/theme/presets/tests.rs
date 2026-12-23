use super::*;
use buffa::Message as _;
use litchi_iwa_protos::{tsa, tsch, tsd, tsp, tst, tswp};

fn reference(identifier: u64) -> ThemeReferenceSnapshot {
    ThemeReferenceSnapshot::new(identifier)
}

#[test]
fn zero_reference_identifiers_are_rejected_before_preset_output() {
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Text)
        .with_reference_list(ThemePresetList::TextListStyle, &[reference(0)])
        .expect("reference list family")
        .encode(ThemePresetEncodeOptions::for_output(512))
        .expect_err("zero native identifiers must be rejected");
    assert!(matches!(
        error,
        ThemePresetError::InvalidFormat(message) if message.contains("non-zero")
    ));
}

fn black() -> ColorWrite {
    ColorWrite::new(0.0, 0.0, 0.0, 1.0, RgbSpace::Srgb)
}

fn white() -> ColorWrite {
    ColorWrite::new(1.0, 1.0, 1.0, 1.0, RgbSpace::Srgb)
}

#[test]
fn all_families_and_typed_lists_match_native_native_bytes() {
    let list = [reference(11), reference(12)];
    let text = ThemePresetArchiveBuilder::new(ThemePresetFamily::Text)
        .with_reference_list(ThemePresetList::TextListStyle, &list)
        .expect("text list")
        .with_reference_list(ThemePresetList::TextParagraphStyle, &list)
        .expect("paragraph list")
        .encode(ThemePresetEncodeOptions::for_output(512))
        .expect("text extension");
    let expected = tswp::ThemePresetsArchive {
        list_style_presets: list
            .iter()
            .map(|value| tsp::Reference {
                identifier: value.identifier,
                ..Default::default()
            })
            .collect(),
        paragraph_style_presets: list
            .iter()
            .map(|value| tsp::Reference {
                identifier: value.identifier,
                ..Default::default()
            })
            .collect(),
        ..Default::default()
    }
    .encode_to_vec();
    assert_eq!(text, expected);

    for (family, list_kind, expected) in [
        (
            ThemePresetFamily::Chart,
            ThemePresetList::ChartStyle,
            tsch::ChartPresetsArchive {
                chart_presets: vec![tsp::Reference {
                    identifier: 11,
                    ..Default::default()
                }],
            }
            .encode_to_vec(),
        ),
        (
            ThemePresetFamily::Table,
            ThemePresetList::TableStyle,
            tst::ThemePresetsArchive {
                table_style_presets: vec![tsp::Reference {
                    identifier: 11,
                    ..Default::default()
                }],
                ..Default::default()
            }
            .encode_to_vec(),
        ),
        (
            ThemePresetFamily::Application,
            ThemePresetList::ApplicationCaptionStyle,
            tsa::ThemePresetsArchive {
                caption_style_presets: vec![tsp::Reference {
                    identifier: 11,
                    ..Default::default()
                }],
                ..Default::default()
            }
            .encode_to_vec(),
        ),
    ] {
        let actual = ThemePresetArchiveBuilder::new(family)
            .with_reference_list(list_kind, &list[..1])
            .expect("family list")
            .encode(ThemePresetEncodeOptions::for_output(128))
            .expect("extension");
        assert_eq!(actual, expected);
    }
}

#[test]
fn drawing_fill_and_shadow_records_match_native_blank_template_bytes() {
    let stops = [
        GradientStopWrite {
            color: white(),
            fraction: 0.0,
            inflection: 0.5,
        },
        GradientStopWrite {
            color: black(),
            fraction: 1.0,
            inflection: 0.5,
        },
    ];
    let gradient = FillWrite::Gradient(GradientWrite {
        kind: GradientKind::Linear,
        stops: &stops,
        opacity: 1.0,
        advanced: false,
        angle_radians: 3.0 * core::f32::consts::FRAC_PI_2,
    });
    let image = FillWrite::Image(ImageFillWrite {
        technique: ImageFillTechnique::Tile,
        tint: Some(white()),
        fill_size: Some(SizeWrite {
            width: 300.0,
            height: 300.0,
        }),
        interprets_untagged_image_data_as_generic: Some(true),
        reference_color: Some(white()),
    });
    let fills = [gradient, image];
    let shadows = [ShadowWrite::drop(black(), 90.0, 2.0, 5, 0.5)];
    let drawing_refs = [reference(99)];
    let actual = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_gradient_fill_presets(&fills)
        .expect("gradient fills")
        .with_shadow_presets(&shadows)
        .expect("shadows")
        .with_reference_list(ThemePresetList::DrawingLine, &drawing_refs)
        .expect("drawing references")
        .encode(ThemePresetEncodeOptions::for_output(4096))
        .expect("drawing extension");
    let expected = tsd::ThemePresetsArchive {
        gradient_fill_presets: vec![
            tsd::FillArchive {
                gradient: Some(tsd::GradientArchive {
                    r#type: Some(0),
                    stops: vec![
                        tsd::gradient_archive::GradientStop {
                            color: Some(tsp::Color {
                                model: 1,
                                r: Some(1.0),
                                g: Some(1.0),
                                b: Some(1.0),
                                rgbspace: Some(1),
                                a: Some(1.0),
                                ..Default::default()
                            }),
                            fraction: Some(0.0),
                            inflection: Some(0.5),
                        },
                        tsd::gradient_archive::GradientStop {
                            color: Some(tsp::Color {
                                model: 1,
                                r: Some(0.0),
                                g: Some(0.0),
                                b: Some(0.0),
                                rgbspace: Some(1),
                                a: Some(1.0),
                                ..Default::default()
                            }),
                            fraction: Some(1.0),
                            inflection: Some(0.5),
                        },
                    ],
                    opacity: Some(1.0),
                    advanced_gradient: Some(false),
                    anglegradient: Some(tsd::AngleGradientArchive {
                        gradientangle: Some(3.0 * core::f32::consts::FRAC_PI_2),
                    }),
                    ..Default::default()
                }),
                ..Default::default()
            },
            tsd::FillArchive {
                image: Some(tsd::ImageFillArchive {
                    technique: Some(2),
                    tint: Some(tsp::Color {
                        model: 1,
                        r: Some(1.0),
                        g: Some(1.0),
                        b: Some(1.0),
                        rgbspace: Some(1),
                        a: Some(1.0),
                        ..Default::default()
                    }),
                    fillsize: Some(tsp::Size {
                        width: 300.0,
                        height: 300.0,
                    }),
                    interprets_untagged_image_data_as_generic: Some(true),
                    referencecolor: Some(tsp::Color {
                        model: 1,
                        r: Some(1.0),
                        g: Some(1.0),
                        b: Some(1.0),
                        rgbspace: Some(1),
                        a: Some(1.0),
                        ..Default::default()
                    }),
                    ..Default::default()
                }),
                ..Default::default()
            },
        ],
        shadow_presets: vec![tsd::ShadowArchive {
            color: Some(tsp::Color {
                model: 1,
                r: Some(0.0),
                g: Some(0.0),
                b: Some(0.0),
                rgbspace: Some(1),
                a: Some(1.0),
                ..Default::default()
            }),
            angle: Some(90.0),
            offset: Some(2.0),
            radius: Some(5),
            opacity: Some(0.5),
            is_enabled: Some(true),
            r#type: Some(0),
            ..Default::default()
        }],
        drawing_line_style_presets: vec![tsp::Reference {
            identifier: 99,
            ..Default::default()
        }],
        ..Default::default()
    }
    .encode_to_vec();
    assert_eq!(actual, expected);
}

#[test]
fn empty_and_contact_shadow_records_match_native_bytes() {
    let shadows = [
        ShadowWrite::empty(),
        ShadowWrite::contact(black(), 9.418_75, 30, 0.75, 0.25),
        ShadowWrite::drop_with_nested_record(black(), 90.0, 2.0, 5, 0.5),
    ];
    let actual = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_shadow_presets(&shadows)
        .expect("shadows")
        .encode(ThemePresetEncodeOptions::for_output(512))
        .expect("shadow extension");
    let expected = tsd::ThemePresetsArchive {
        shadow_presets: vec![
            tsd::ShadowArchive::default(),
            tsd::ShadowArchive {
                color: Some(tsp::Color {
                    model: 1,
                    r: Some(0.0),
                    g: Some(0.0),
                    b: Some(0.0),
                    rgbspace: Some(1),
                    a: Some(1.0),
                    ..Default::default()
                }),
                angle: Some(0.0),
                offset: Some(9.418_75),
                radius: Some(30),
                opacity: Some(0.75),
                is_enabled: Some(true),
                r#type: Some(1),
                contact_shadow: Some(tsd::ContactShadowArchive {
                    height: Some(0.25),
                    ..Default::default()
                }),
                ..Default::default()
            },
            tsd::ShadowArchive {
                color: Some(tsp::Color {
                    model: 1,
                    r: Some(0.0),
                    g: Some(0.0),
                    b: Some(0.0),
                    rgbspace: Some(1),
                    a: Some(1.0),
                    ..Default::default()
                }),
                angle: Some(90.0),
                offset: Some(2.0),
                radius: Some(5),
                opacity: Some(0.5),
                is_enabled: Some(true),
                r#type: Some(0),
                drop_shadow: Some(tsd::DropShadowArchive {}),
                ..Default::default()
            },
        ],
        ..Default::default()
    }
    .encode_to_vec();
    assert_eq!(actual, expected);
}

#[test]
fn family_mismatch_and_finite_limits_preempt_encoding() {
    let refs = [reference(1)];
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Text)
        .with_reference_list(ThemePresetList::ChartStyle, &refs)
        .expect_err("mismatched family");
    assert!(matches!(error, ThemePresetError::FamilyMismatch { .. }));

    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Text)
        .with_reference_list(ThemePresetList::TextListStyle, &refs)
        .expect("list")
        .encode(ThemePresetEncodeOptions::new(1, 128, 4096, 16))
        .expect_err("output ceiling");
    assert_eq!(error.resource_limit(), Some(ThemePresetLimit::OutputBytes));

    let color = ColorWrite::new(f32::NAN, 0.0, 0.0, 1.0, RgbSpace::Srgb);
    let fills = [FillWrite::Solid(color)];
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_gradient_fill_presets(&fills)
        .expect("fills")
        .encode(ThemePresetEncodeOptions::for_output(1024))
        .expect_err("non-finite color");
    assert!(matches!(error, ThemePresetError::InvalidFormat(_)));

    let empty_fill = [FillWrite::Empty];
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_gradient_fill_presets(&empty_fill)
        .expect("empty fill")
        .encode(ThemePresetEncodeOptions::new(64, 16, 256, 1))
        .expect_err("empty fill still has nested message depth");
    assert_eq!(error.resource_limit(), Some(ThemePresetLimit::Nesting));

    let empty_shadow = [ShadowWrite::empty()];
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_shadow_presets(&empty_shadow)
        .expect("empty shadow")
        .encode(ThemePresetEncodeOptions::new(64, 16, 256, 1))
        .expect_err("empty shadow still has nested message depth");
    assert_eq!(error.resource_limit(), Some(ThemePresetLimit::Nesting));
}

#[test]
fn later_gradient_checks_remaining_output_before_stop_validation() {
    let valid = GradientStopWrite {
        color: black(),
        fraction: 0.0,
        inflection: 0.5,
    };
    let mut invalid_stops = [valid; 2];
    invalid_stops[1].color = ColorWrite::new(f32::NAN, 0.0, 0.0, 1.0, RgbSpace::Srgb);
    let fills = [
        FillWrite::Solid(black()),
        FillWrite::Gradient(GradientWrite {
            kind: GradientKind::Linear,
            stops: &invalid_stops,
            opacity: 1.0,
            advanced: true,
            angle_radians: 0.0,
        }),
    ];
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_gradient_fill_presets(&fills)
        .expect("fills")
        .encode(ThemePresetEncodeOptions::new(110, 1000, 10000, 16))
        .expect_err("aggregate output must reject before the invalid stop");
    assert_eq!(error.resource_limit(), Some(ThemePresetLimit::OutputBytes));
}

#[test]
fn gradient_stop_validation_is_interleaved_with_budget_admission() {
    let valid = GradientStopWrite {
        color: black(),
        fraction: 0.0,
        inflection: 0.5,
    };
    let mut stops = [valid; 65];
    stops[64].color = ColorWrite::new(f32::NAN, 0.0, 0.0, 1.0, RgbSpace::Srgb);
    let fills = [FillWrite::Gradient(GradientWrite {
        kind: GradientKind::Linear,
        stops: &stops,
        opacity: 1.0,
        advanced: true,
        angle_radians: 0.0,
    })];
    let error = ThemePresetArchiveBuilder::new(ThemePresetFamily::Drawing)
        .with_gradient_fill_presets(&fills)
        .expect("fills")
        .encode(ThemePresetEncodeOptions::new(4096, 1, 4096, 16))
        .expect_err("field admission must preempt late stop validation");
    assert_eq!(error.resource_limit(), Some(ThemePresetLimit::Fields));
}

#[test]
fn encode_requirements_are_exact_before_output_allocation() {
    let references = [reference(7), reference(9)];
    let builder = ThemePresetArchiveBuilder::new(ThemePresetFamily::Text)
        .with_reference_list(ThemePresetList::TextListStyle, &references)
        .expect("text reference list");
    let options = ThemePresetEncodeOptions::for_output(1024);
    let requirements = builder
        .encode_requirements(options)
        .expect("bounded measurement");
    let expected_length = requirements.output_bytes();
    let exact_options = requirements.exact_options();
    let below_options = exact_options.with_max_output_bytes(expected_length - 1);
    let public_output = builder
        .encode(exact_options)
        .expect("public encode wrapper");
    let output = requirements.encode().expect("exact measured limits");
    assert_eq!(output.len(), expected_length);
    assert_eq!(public_output, output);

    let error = builder
        .encode_requirements(below_options)
        .expect_err("one output byte below the measured extension must fail");
    assert_eq!(error.resource_limit(), Some(ThemePresetLimit::OutputBytes));
}
