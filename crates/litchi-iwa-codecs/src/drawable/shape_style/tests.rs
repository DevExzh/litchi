//! Buffa-differential tests of the straight-line codec (test-only oracle).

use buffa::Message;

use super::{Error, Geometry, LINE_FLAGS, Limits, line, rewrite_line};
use litchi_iwa_protos::{tsd, tsp, tswp};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn element(kind: tsp::path::ElementType, x: f32) -> tsp::path::Element {
    tsp::path::Element {
        r#type: kind as i32,
        points: vec![tsp::Point { x, y: 0.0 }],
    }
}

fn shape(width: f32, flip: bool, elements: Vec<tsp::path::Element>) -> Vec<u8> {
    tswp::ShapeInfoArchive {
        super_: tsd::ShapeArchive {
            super_: tsd::DrawableArchive {
                geometry: Some(tsd::GeometryArchive {
                    position: Some(tsp::Point { x: 10.0, y: 20.0 }),
                    size: Some(tsp::Size { width, height: 0.0 }),
                    flags: Some(LINE_FLAGS),
                    angle: Some(30.0),
                }),
                ..Default::default()
            },
            pathsource: Some(tsd::PathSourceArchive {
                horizontal_flip: Some(flip),
                vertical_flip: Some(false),
                bezier_path_source: Some(tsd::BezierPathSourceArchive {
                    natural_size: Some(tsp::Size { width, height: 0.0 }),
                    path: Some(tsp::Path { elements }),
                    ..Default::default()
                }),
                ..Default::default()
            }),
            ..Default::default()
        },
        ..Default::default()
    }
    .encode_to_vec()
}

fn straight(width: f32, flip: bool) -> Vec<u8> {
    use tsp::path::ElementType;
    shape(
        width,
        flip,
        vec![
            element(ElementType::MoveTo, 0.0),
            element(ElementType::LineTo, width),
        ],
    )
}

#[test]
fn straight_lines_are_read() -> TestResult {
    let data = straight(100.0, true);
    let read = line(&data, Limits::DEFAULT)?.ok_or("not a line")?;
    assert_eq!(read.natural_width, 100.0);
    assert!(read.horizontal_flip);
    assert_eq!(read.geometry.position, Some([10.0, 20.0]));
    assert_eq!(read.geometry.size, Some([100.0, 0.0]));
    assert_eq!(read.geometry.flags, Some(LINE_FLAGS));
    assert_eq!(read.geometry.angle, Some(30.0));

    use tsp::path::ElementType;
    let curve = shape(
        100.0,
        false,
        vec![
            element(ElementType::MoveTo, 0.0),
            element(ElementType::CurveTo, 100.0),
        ],
    );
    assert_eq!(line(&curve, Limits::DEFAULT)?, None);
    let three = shape(
        100.0,
        false,
        vec![
            element(ElementType::MoveTo, 0.0),
            element(ElementType::LineTo, 50.0),
            element(ElementType::LineTo, 100.0),
        ],
    );
    assert_eq!(line(&three, Limits::DEFAULT)?, None);
    Ok(())
}

#[test]
fn a_scaled_straight_path_keeps_its_local_points() -> TestResult {
    use tsp::path::ElementType;
    let horizontal = |x| {
        shape(
            200.0,
            true,
            vec![
                element(ElementType::MoveTo, 0.0),
                element(ElementType::LineTo, x),
            ],
        )
    };
    for bad in [0.0, -1.0, f32::INFINITY, f32::NAN] {
        assert!(line(&horizontal(bad), Limits::DEFAULT)?.is_none());
    }
    let data = horizontal(141.42136);
    let original = line(&data, Limits::DEFAULT)?.ok_or("scaled line")?;
    assert_eq!(original.natural_width, 200.0);
    assert!(original.horizontal_flip);
    let mut geometry = original.geometry;
    geometry.size = Some([180.0, 0.0]);
    geometry.angle = Some(90.0);
    let output = rewrite_line(&data, geometry, 180.0, Limits::DEFAULT)?;
    let updated = line(output.as_bytes(), Limits::DEFAULT)?.ok_or("resized line")?;
    assert_eq!(updated.natural_width, 180.0);
    assert_eq!(updated.geometry, geometry);
    assert!(updated.horizontal_flip);
    let points = |data: &[u8]| -> Result<tsp::Path, Box<dyn std::error::Error>> {
        Ok(tswp::ShapeInfoArchive::decode_from_slice(data)?
            .super_
            .pathsource
            .and_then(|path| path.bezier_path_source)
            .and_then(|bezier| bezier.path)
            .ok_or("path")?)
    };
    assert_eq!(points(&data)?, points(output.as_bytes())?);
    Ok(())
}

#[test]
fn rewriting_a_line_patches_in_place() -> TestResult {
    let data = straight(100.0, false);
    let geometry = Geometry {
        position: Some([5.0, 7.0]),
        size: Some([80.0, 0.0]),
        flags: Some(LINE_FLAGS),
        angle: Some(45.0),
    };
    let output = rewrite_line(&data, geometry, 80.0, Limits::DEFAULT)?;
    assert!(output.changed());
    assert_eq!(output.as_bytes().len(), data.len());
    let decoded = tswp::ShapeInfoArchive::decode_from_slice(output.as_bytes())?;
    let stored = decoded.super_.super_.geometry.ok_or("geometry")?;
    assert_eq!(stored.position, Some(tsp::Point { x: 5.0, y: 7.0 }));
    assert_eq!(stored.angle, Some(45.0));
    let bezier = decoded
        .super_
        .pathsource
        .and_then(|path| path.bezier_path_source)
        .ok_or("bezier")?;
    assert_eq!(bezier.natural_size.map(|size| size.width), Some(80.0));
    let elements = bezier.path.ok_or("path")?.elements;
    assert_eq!(elements[1].points[0].x, 80.0);
    assert_eq!(elements[0].points[0].x, 0.0);

    let read = line(output.as_bytes(), Limits::DEFAULT)?.ok_or("line")?;
    assert_eq!(read.geometry, geometry);
    let same = rewrite_line(output.as_bytes(), geometry, 80.0, Limits::DEFAULT)?;
    assert!(!same.changed());
    Ok(())
}

#[test]
fn non_lines_are_refused() {
    use tsp::path::ElementType;
    let curve = shape(
        100.0,
        false,
        vec![
            element(ElementType::MoveTo, 0.0),
            element(ElementType::CurveTo, 100.0),
        ],
    );
    let geometry = Geometry {
        position: Some([0.0, 0.0]),
        size: Some([1.0, 0.0]),
        flags: Some(LINE_FLAGS),
        angle: Some(0.0),
    };
    assert!(matches!(
        rewrite_line(&curve, geometry, 1.0, Limits::DEFAULT),
        Err(Error::Malformed { .. })
    ));
    assert!(matches!(
        line(&[0x0a, 0x05], Limits::DEFAULT),
        Err(Error::Malformed { .. })
    ));
}

fn rgb(r: f32) -> tsp::Color {
    tsp::Color {
        model: tsp::color::ColorModel::Rgb as i32,
        r: Some(r),
        g: Some(0.5),
        b: Some(0.25),
        a: Some(1.0),
        rgbspace: Some(tsp::color::RgbColorSpace::P3 as i32),
        ..Default::default()
    }
}

#[test]
fn native_fills_and_strokes_decode_like_the_generated_types() -> TestResult {
    use super::native;
    let fill = tsd::FillArchive {
        image: Some(tsd::ImageFillArchive {
            imagedata: Some(tsp::DataReference { identifier: 42 }),
            technique: Some(4),
            tint: Some(rgb(0.1)),
            fillsize: Some(tsp::Size {
                width: 30.0,
                height: 20.0,
            }),
            interprets_untagged_image_data_as_generic: Some(true),
            ..Default::default()
        }),
        ..Default::default()
    };
    let decoded = native::fill(&fill.encode_to_vec(), Limits::DEFAULT)?;
    let image = decoded.image.ok_or("image")?;
    assert_eq!(image.data, Some(42));
    assert_eq!(image.technique, Some(4));
    assert_eq!(image.fill_size, Some([30.0, 20.0]));
    assert_eq!(image.generic, Some(true));
    assert_eq!(image.tint.map(|color| color.rgb_space), Some(Some(2)));
    assert!(!image.is_legacy && decoded.color.is_none() && decoded.gradient.is_none());

    let gradient = tsd::FillArchive {
        gradient: Some(tsd::GradientArchive {
            r#type: Some(1),
            stops: vec![tsd::gradient_archive::GradientStop {
                color: Some(rgb(0.3)),
                fraction: Some(0.0),
                inflection: Some(0.5),
            }],
            opacity: Some(0.8),
            advanced_gradient: Some(true),
            anglegradient: Some(tsd::AngleGradientArchive {
                gradientangle: Some(1.5),
            }),
            transformgradient: None,
        }),
        ..Default::default()
    };
    let decoded = native::fill(&gradient.encode_to_vec(), Limits::DEFAULT)?;
    let gradient = decoded.gradient.ok_or("gradient")?;
    assert_eq!(
        (gradient.kind, gradient.opacity, gradient.angle),
        (Some(1), Some(0.8), Some(1.5))
    );
    assert_eq!(
        gradient.stops[0].color.and_then(|color| color.rgba[0]),
        Some(0.3)
    );

    let stroke = tsd::StrokeArchive {
        color: Some(rgb(0.9)),
        width: Some(2.0),
        cap: Some(1),
        join: Some(2),
        miter_limit: Some(4.0),
        pattern: Some(tsd::StrokePatternArchive {
            r#type: Some(0),
            phase: Some(0.0),
            count: Some(2),
            pattern: vec![2.0, 2.0, 0.0, 0.0, 0.0, 0.0],
        }),
        ..Default::default()
    };
    let decoded = native::stroke(&stroke.encode_to_vec(), Limits::DEFAULT)?;
    assert_eq!(
        (decoded.width, decoded.cap, decoded.join),
        (Some(2.0), Some(1), Some(2))
    );
    let pattern = decoded.pattern.ok_or("pattern")?;
    assert_eq!(pattern.count, Some(2));
    assert_eq!(pattern.lengths, vec![2.0, 2.0, 0.0, 0.0, 0.0, 0.0]);
    assert!(!decoded.is_special);
    Ok(())
}

#[test]
fn native_encoders_match_the_generated_encoder() -> TestResult {
    use super::native;
    let stroke = tsd::StrokeArchive {
        color: Some(rgb(0.9)),
        width: Some(2.0),
        cap: Some(1),
        join: Some(0),
        miter_limit: Some(4.0),
        pattern: Some(tsd::StrokePatternArchive {
            r#type: Some(0),
            phase: Some(0.0),
            count: Some(2),
            pattern: vec![2.0, 2.0, 0.0, 0.0, 0.0, 0.0],
        }),
        ..Default::default()
    };
    let bytes = stroke.encode_to_vec();
    assert_eq!(
        native::encode_stroke(&native::stroke(&bytes, Limits::DEFAULT)?),
        bytes
    );
    for fill in [
        tsd::FillArchive::default(),
        tsd::FillArchive {
            color: Some(rgb(0.4)),
            ..Default::default()
        },
        tsd::FillArchive {
            gradient: Some(tsd::GradientArchive {
                r#type: Some(0),
                stops: vec![
                    tsd::gradient_archive::GradientStop {
                        color: Some(rgb(0.1)),
                        fraction: Some(0.0),
                        inflection: Some(0.5),
                    },
                    tsd::gradient_archive::GradientStop {
                        color: Some(rgb(0.2)),
                        fraction: Some(1.0),
                        inflection: Some(0.5),
                    },
                ],
                opacity: Some(1.0),
                advanced_gradient: Some(false),
                anglegradient: Some(tsd::AngleGradientArchive {
                    gradientangle: Some(1.25),
                }),
                transformgradient: None,
            }),
            ..Default::default()
        },
        tsd::FillArchive {
            image: Some(tsd::ImageFillArchive {
                imagedata: Some(tsp::DataReference { identifier: 9 }),
                technique: Some(1),
                tint: Some(rgb(0.3)),
                fillsize: Some(tsp::Size {
                    width: 10.0,
                    height: 20.0,
                }),
                interprets_untagged_image_data_as_generic: Some(false),
                referencecolor: Some(rgb(0.6)),
                ..Default::default()
            }),
            ..Default::default()
        },
    ] {
        let bytes = fill.encode_to_vec();
        assert_eq!(
            native::encode_fill(&native::fill(&bytes, Limits::DEFAULT)?),
            bytes
        );
    }
    Ok(())
}

#[test]
fn stroke_merges_keep_unknown_fields() -> TestResult {
    use crate::chart::style::merge::{merge, schema};
    let mut existing = tsd::StrokeArchive {
        color: Some(rgb(0.1)),
        width: Some(1.0),
        ..Default::default()
    }
    .encode_to_vec();
    existing.extend([0xa0, 0x06, 0x07]); // unknown field 100 = 7
    let replacement = tsd::StrokeArchive {
        color: Some(rgb(0.9)),
        width: Some(3.0),
        cap: Some(1),
        ..Default::default()
    }
    .encode_to_vec();
    let merged = merge(&existing, &replacement, schema::STROKE, Limits::DEFAULT)?;
    let decoded = tsd::StrokeArchive::decode_from_slice(merged.as_slice())?;
    assert_eq!((decoded.width, decoded.cap), (Some(3.0), Some(1)));
    assert_eq!(decoded.color.and_then(|color| color.r), Some(0.9));
    assert!(
        merged.ends_with(&[0xa0, 0x06, 0x07]) || merged.windows(3).any(|w| w == [0xa0, 0x06, 0x07])
    );
    assert_eq!(
        merge(&replacement, &replacement, schema::STROKE, Limits::DEFAULT)?,
        replacement
    );
    Ok(())
}
