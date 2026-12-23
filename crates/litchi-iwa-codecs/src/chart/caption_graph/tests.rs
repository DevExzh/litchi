use super::*;
use buffa::Message;
use litchi_iwa_protos::{tsa, tsd, tsp, tss, tswp};

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        ..Default::default()
    }
}

fn color(alpha: f32) -> tsp::Color {
    tsp::Color {
        model: 1,
        r: Some(0.0),
        g: Some(0.0),
        b: Some(0.0),
        rgbspace: Some(1),
        a: Some(alpha),
        ..Default::default()
    }
}

fn object_attributes(object: Option<tsp::Reference>) -> tswp::ObjectAttributeTable {
    tswp::ObjectAttributeTable {
        entries: vec![tswp::object_attribute_table::ObjectAttribute {
            character_index: 0,
            object,
        }],
    }
}

fn para_data() -> tswp::ParaDataAttributeTable {
    tswp::ParaDataAttributeTable {
        entries: vec![tswp::para_data_attribute_table::ParaDataAttribute {
            character_index: 0,
            first: 0,
            second: 0,
        }],
    }
}

fn oracle_style(write: CaptionGraphWrite<'_>) -> Vec<u8> {
    oracle_style_kind(write, CaptionGraphKind::Caption)
}

fn oracle_style_kind(write: CaptionGraphWrite<'_>, kind: CaptionGraphKind) -> Vec<u8> {
    tswp::ShapeStyleArchive {
        super_: tsd::ShapeStyleArchive {
            super_: tss::StyleArchive {
                style_identifier: Some(kind.style_identifier().to_owned()),
                stylesheet: Some(reference(write.stylesheet_identifier)),
                ..Default::default()
            },
            override_count: Some(7),
            shape_properties: Some(tsd::ShapeStylePropertiesArchive {
                fill: Some(tsd::FillArchive {
                    color: Some(color(0.0)),
                    ..Default::default()
                }),
                stroke: Some(tsd::StrokeArchive {
                    color: Some(color(1.0)),
                    width: Some(1.0),
                    cap: Some(0),
                    join: Some(0),
                    miter_limit: Some(4.0),
                    pattern: Some(tsd::StrokePatternArchive {
                        r#type: Some(2),
                        phase: Some(0.0),
                        count: Some(0),
                        pattern: vec![0.0; 6],
                    }),
                    ..Default::default()
                }),
                opacity: Some(1.0),
                shadow: Some(tsd::ShadowArchive {
                    color: Some(color(1.0)),
                    angle: Some(315.0),
                    offset: Some(5.0),
                    radius: Some(1),
                    opacity: Some(1.0),
                    is_enabled: Some(false),
                    r#type: Some(0),
                    ..Default::default()
                }),
                reflection: Some(tsd::ReflectionArchive::default()),
                ..Default::default()
            }),
        },
        override_count: Some(7),
        shape_properties: Some(tswp::ShapeStylePropertiesArchive {
            padding: Some(tswp::PaddingArchive {
                left: Some(4.0),
                top: Some(4.0),
                right: Some(4.0),
                bottom: Some(4.0),
            }),
            paragraph_style: Some(reference(write.paragraph_style_identifier)),
            ..Default::default()
        }),
    }
    .encode_to_vec()
}

fn oracle_path(width: f32) -> tsd::PathSourceArchive {
    let point = |x, y| tsp::Point { x, y };
    let element = |r#type, points| tsp::path::Element { r#type, points };
    tsd::PathSourceArchive {
        horizontal_flip: Some(false),
        vertical_flip: Some(false),
        bezier_path_source: Some(tsd::BezierPathSourceArchive {
            natural_size: Some(tsp::Size { width, height: 0.0 }),
            path: Some(tsp::Path {
                elements: vec![
                    element(1, vec![point(0.0, 0.0)]),
                    element(2, vec![point(100.0, 0.0)]),
                    element(2, vec![point(100.0, 100.0)]),
                    element(2, vec![point(0.0, 100.0)]),
                    element(5, Vec::new()),
                    element(1, vec![point(0.0, 0.0)]),
                ],
            }),
            ..Default::default()
        }),
        ..Default::default()
    }
}

fn oracle_info(write: CaptionGraphWrite<'_>) -> Vec<u8> {
    oracle_info_kind(write, CaptionGraphKind::Caption)
}

fn oracle_info_kind(write: CaptionGraphWrite<'_>, kind: CaptionGraphKind) -> Vec<u8> {
    tsa::CaptionInfoArchive {
        super_: tswp::ShapeInfoArchive {
            super_: tsd::ShapeArchive {
                super_: tsd::DrawableArchive {
                    geometry: Some(tsd::GeometryArchive {
                        position: Some(tsp::Point { x: 0.0, y: 0.0 }),
                        size: Some(tsp::Size {
                            width: write.drawable_width,
                            height: 0.0,
                        }),
                        flags: Some(1),
                        angle: Some(0.0),
                    }),
                    parent: Some(reference(write.drawable_identifier)),
                    exterior_text_wrap: Some(tsd::ExteriorTextWrapArchive {
                        r#type: Some(4),
                        direction: Some(2),
                        fit_type: Some(1),
                        margin: Some(12.0),
                        alpha_threshold: Some(0.5),
                        is_html_wrap: Some(false),
                    }),
                    locked: Some(false),
                    aspect_ratio_locked: Some(false),
                    title_hidden: Some(false),
                    caption_hidden: Some(false),
                    ..Default::default()
                },
                style: Some(reference(write.style_identifier)),
                pathsource: Some(oracle_path(write.drawable_width)),
                stroke_pattern_offset_distance: Some(0.0),
                ..Default::default()
            },
            deprecated_storage: Some(reference(write.storage_identifier)),
            owned_storage: Some(reference(write.storage_identifier)),
            is_text_box: Some(true),
            ..Default::default()
        },
        placement: Some(reference(write.placement_identifier)),
        child_info_kind: Some(kind.child_info_kind() as i32),
    }
    .encode_to_vec()
}

fn oracle_storage(write: CaptionGraphWrite<'_>) -> Vec<u8> {
    tswp::StorageArchive {
        style_sheet: Some(reference(write.stylesheet_identifier)),
        text: vec![write.text.to_owned()],
        in_document: Some(true),
        table_para_style: Some(object_attributes(Some(reference(
            write.paragraph_style_identifier,
        )))),
        table_para_data: Some(para_data()),
        table_para_starts: Some(para_data()),
        table_language: write.language.map(|language| tswp::StringAttributeTable {
            entries: vec![tswp::string_attribute_table::StringAttribute {
                character_index: 0,
                object: Some(language.to_owned()),
            }],
        }),
        table_para_bidi: Some(para_data()),
        table_drop_cap_style: Some(object_attributes(None)),
        ..Default::default()
    }
    .encode_to_vec()
}

fn oracle_placement() -> Vec<u8> {
    oracle_placement_kind(CaptionGraphKind::Caption)
}

fn oracle_placement_kind(kind: CaptionGraphKind) -> Vec<u8> {
    let (caption_anchor, drawable_anchor) = kind.placement_anchors(CaptionGraphProfile::Inline);
    tsa::CaptionPlacementArchive {
        caption_anchor_location: Some(caption_anchor as i32),
        drawable_anchor_location: Some(drawable_anchor as i32),
    }
    .encode_to_vec()
}

fn write<'a>(text: &'a str, language: Option<&'a str>) -> CaptionGraphWrite<'a> {
    CaptionGraphWrite {
        drawable_identifier: 100,
        style_identifier: 201,
        info_identifier: 202,
        storage_identifier: 203,
        placement_identifier: 204,
        stylesheet_identifier: 300,
        paragraph_style_identifier: 301,
        drawable_width: 640.5,
        text,
        language,
    }
}

#[test]
fn canonical_payloads_match_generated_oracle() {
    let write = write("Caption — 北区", Some("zh-Hans"));
    let output = encode_caption_graph_with_report(write, EncodeOptions::for_text(write.text))
        .expect("canonical graph");
    assert_eq!(output.payloads().style(), oracle_style(write));
    assert_eq!(output.payloads().info(), oracle_info(write));
    assert_eq!(output.payloads().storage(), oracle_storage(write));
    assert_eq!(output.payloads().placement(), oracle_placement());
    assert_eq!(
        output.report().output_bytes(),
        output
            .payloads()
            .parts_for_test()
            .into_iter()
            .map(<[u8]>::len)
            .sum()
    );
    assert_eq!(output.report().fields(), GRAPH_FIELDS_WITH_LANGUAGE);
    assert_eq!(output.report().allocations(), GRAPH_OBJECTS);
}

#[test]
fn inline_title_profile_matches_generated_oracle_and_anchors() {
    let write = write("Title — 北区", Some("zh-Hans"));
    let output = encode_caption_graph_with_profile_with_report(
        write,
        CaptionGraphKind::Title,
        CaptionGraphProfile::Inline,
        EncodeOptions::for_text(write.text),
    )
    .expect("canonical title graph");
    assert_eq!(
        output.payloads().style(),
        oracle_style_kind(write, CaptionGraphKind::Title)
    );
    assert_eq!(
        output.payloads().info(),
        oracle_info_kind(write, CaptionGraphKind::Title)
    );
    assert_eq!(output.payloads().storage(), oracle_storage(write));
    assert_eq!(
        output.payloads().placement(),
        oracle_placement_kind(CaptionGraphKind::Title)
    );

    let style =
        tswp::ShapeStyleArchive::decode_from_slice(output.payloads().style()).expect("style");
    assert_eq!(
        style.super_.super_.style_identifier.as_deref(),
        Some(TITLE_STYLE_IDENTIFIER)
    );
    let info = tsa::CaptionInfoArchive::decode_from_slice(output.payloads().info()).expect("info");
    assert_eq!(info.child_info_kind, Some(2));
    let placement = tsa::CaptionPlacementArchive::decode_from_slice(output.payloads().placement())
        .expect("placement");
    assert_eq!(placement.caption_anchor_location, Some(1));
    assert_eq!(placement.drawable_anchor_location, Some(7));
}

#[test]
fn componentized_profile_swaps_only_the_placement_anchors() {
    let write = write("Componentized", Some("en"));
    for (kind, anchors) in [
        (CaptionGraphKind::Caption, (Some(1), Some(7))),
        (CaptionGraphKind::Title, (Some(7), Some(1))),
    ] {
        let inline = encode_caption_graph_with_profile_with_report(
            write,
            kind,
            CaptionGraphProfile::Inline,
            EncodeOptions::for_text(write.text),
        )
        .expect("inline graph");
        let componentized = encode_caption_graph_with_profile_with_report(
            write,
            kind,
            CaptionGraphProfile::Componentized,
            EncodeOptions::for_text(write.text),
        )
        .expect("componentized graph");
        assert_eq!(componentized.payloads().style(), inline.payloads().style());
        assert_eq!(componentized.payloads().info(), inline.payloads().info());
        assert_eq!(
            componentized.payloads().storage(),
            inline.payloads().storage()
        );
        let placement =
            tsa::CaptionPlacementArchive::decode_from_slice(componentized.payloads().placement())
                .expect("placement");
        assert_eq!(
            (
                placement.caption_anchor_location,
                placement.drawable_anchor_location
            ),
            anchors
        );
    }
}

#[test]
fn legacy_caption_entry_point_is_exact_inline_caption_profile() {
    let write = write("Caption compatibility", None);
    let legacy = encode_caption_graph_with_report(write, EncodeOptions::for_text(write.text))
        .expect("legacy caption graph");
    let explicit = encode_caption_graph_with_profile_with_report(
        write,
        CaptionGraphKind::Caption,
        CaptionGraphProfile::Inline,
        EncodeOptions::for_text(write.text),
    )
    .expect("explicit caption graph");
    assert_eq!(legacy, explicit);
}

#[test]
fn inline_title_profile_replays_exact_report_limits() {
    let write = write("bounded title", Some("en"));
    let baseline = encode_caption_graph_with_kind_with_report(
        write,
        CaptionGraphKind::Title,
        EncodeOptions::for_text(write.text),
    )
    .expect("baseline title graph");
    let report = baseline.report();
    let exact = EncodeOptions::new(
        report.output_bytes(),
        report.text_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.allocations(),
    );
    assert!(
        encode_caption_graph_with_kind_with_report(write, CaptionGraphKind::Title, exact).is_ok()
    );
    for limited in [
        exact.with_max_output_bytes(report.output_bytes() - 1),
        exact.with_max_text_bytes(report.text_bytes() - 1),
        exact.with_max_fields(report.fields() - 1),
        exact.with_max_work_bytes(report.work_bytes() - 1),
        exact.with_max_depth(report.max_depth() - 1),
        exact.with_max_allocations(report.allocations() - 1),
    ] {
        assert!(matches!(
            encode_caption_graph_with_kind_with_report(write, CaptionGraphKind::Title, limited),
            Err(EncodeError::Resource(_))
        ));
    }
}

#[test]
fn empty_text_and_absent_language_preserve_presence() {
    let write = write("", None);
    let output = encode_caption_graph_with_report(write, EncodeOptions::for_text(write.text))
        .expect("empty active caption graph");
    assert_eq!(output.payloads().storage(), oracle_storage(write));
    let decoded =
        tswp::StorageArchive::decode_from_slice(output.payloads().storage()).expect("storage");
    assert_eq!(decoded.text, vec![String::new()]);
    assert!(decoded.table_language.is_none());
    assert_eq!(output.report().fields(), GRAPH_FIELDS_WITHOUT_LANGUAGE);
}

#[test]
fn invalid_identity_geometry_and_language_are_rejected() {
    let baseline = write("caption", None);
    for invalid in [
        CaptionGraphWrite {
            style_identifier: 0,
            ..baseline
        },
        CaptionGraphWrite {
            style_identifier: baseline.stylesheet_identifier,
            ..baseline
        },
        CaptionGraphWrite {
            drawable_width: f32::NAN,
            ..baseline
        },
        CaptionGraphWrite {
            drawable_width: 0.0,
            ..baseline
        },
        CaptionGraphWrite {
            language: Some(""),
            ..baseline
        },
    ] {
        assert_eq!(
            encode_caption_graph_with_report(invalid, EncodeOptions::for_text(invalid.text)),
            Err(EncodeError::InvalidInput)
        );
    }
}

#[test]
fn exact_resource_limits_are_accepted_and_minus_one_refused() {
    let write = write("bounded caption", Some("en"));
    let baseline = encode_caption_graph_with_report(write, EncodeOptions::for_text(write.text))
        .expect("baseline");
    let report = baseline.report();
    let exact = EncodeOptions::new(
        report.output_bytes(),
        report.text_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.allocations(),
    );
    assert!(encode_caption_graph_with_report(write, exact).is_ok());
    for limited in [
        exact.with_max_output_bytes(report.output_bytes() - 1),
        exact.with_max_text_bytes(report.text_bytes() - 1),
        exact.with_max_fields(report.fields() - 1),
        exact.with_max_work_bytes(report.work_bytes() - 1),
        exact.with_max_depth(report.max_depth() - 1),
        exact.with_max_allocations(report.allocations() - 1),
    ] {
        assert!(matches!(
            encode_caption_graph_with_report(write, limited),
            Err(EncodeError::Resource(_))
        ));
    }
    assert_eq!(canonical_standin_payload(), &[]);
    assert_eq!(
        tsd::StandinCaptionArchive::decode_from_slice(canonical_standin_payload())
            .expect("stand-in"),
        tsd::StandinCaptionArchive::default()
    );
}

trait PayloadSlicesForTest {
    fn parts_for_test(&self) -> [&[u8]; GRAPH_OBJECTS];
}

impl PayloadSlicesForTest for CaptionGraphPayloads {
    fn parts_for_test(&self) -> [&[u8]; GRAPH_OBJECTS] {
        [self.style(), self.info(), self.storage(), self.placement()]
    }
}
